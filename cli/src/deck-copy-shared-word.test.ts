// A box of two paragraphs that share a word, a name over a role, copied by a new line of its kind with words of its
// own: each of the copy's paragraphs takes the words its line gives it, in the save that makes it, as any paragraph
// takes an edit, and no answer names a shape where a paragraph was wanted. A table cell of two such paragraphs takes
// an edit of the second the same way.
import { readFileSync } from "node:fs";
import { box, writePptx, type GPiece } from "@agentic-office/bench/generator/pptx";
import { DEFAULT_LIMITS, openPackage, partXml } from "@agentic-office/service/core";
import { afterEach, expect, it } from "vitest";
import { ao, edit, pieceAdded } from "./testing/deck-folder.ts";
import { partsRewritten } from "./testing/decks.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

/** A rounded box of a bold name over its role, the role starting with the name. */
const SETTER: GPiece = {
  kind: "shape",
  name: "Setter 2",
  geom: "roundRect",
  box: box(1, 2.3, 3, 1),
  fill: { rgb: "F2E6D9" },
  line: { rgb: "7A4B1F" },
  body: {
    paras: [
      { runs: [{ text: "Saggar", size: 16, bold: true }] },
      { runs: [{ text: "Saggar setter", size: 12 }] },
    ],
  },
};

/** One slide: a title and `piece`. */
const deck = (piece: GPiece): Uint8Array =>
  writePptx({
    title: "Saggar crew",
    theme: {
      name: "Office",
      colors: {
        dk1: "000000",
        lt1: "FFFFFF",
        dk2: "44546A",
        lt2: "E7E6E6",
        accent1: "4472C4",
        accent2: "ED7D31",
        accent3: "A5A5A5",
        accent4: "FFC000",
        accent5: "5B9BD5",
        accent6: "70AD47",
        hlink: "0563C1",
        folHlink: "954F72",
      },
      major: "Calibri Light",
      minor: "Calibri",
    },
    sectionTitleSize: 40,
    slides: [
      {
        layout: "Title Only",
        pieces: [
          {
            kind: "shape",
            name: "Title 1",
            ph: { type: "title", idx: 0 },
            body: { paras: [{ runs: [{ text: "Saggar crew" }] }] },
          },
          piece,
        ],
      },
    ],
    charts: [],
    media: [],
  });

/** Each paragraph of the saved slide's `tag` that holds `words`: its words and its size in hundredths of a point. */
function parasOf(file: string, words: string, tag = "p:sp"): string[] {
  const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["presentation"]);
  const read = opened.ok ? partXml(opened.doc, "/ppt/slides/slide1.xml") : null;
  const xml = read?.ok === true ? read.xml.text : "";
  const all = xml.matchAll(new RegExp(`<${tag}\\b[^>]*>.*?</${tag}>`, "gsu"));
  const piece = [...all].map((m) => m[0]).find((s) => s.includes(words)) ?? "";
  return [...piece.matchAll(/<a:p>.*?<\/a:p>/gsu)].map((p) => {
    const text = [...p[0].matchAll(/<a:t>([^<]*)<\/a:t>/gu)].map((t) => t[1] ?? "").join("");
    return `${text} ${/sz="(\d+)"/u.exec(p[0])?.[1] ?? "?"}`;
  });
}

it("writes each paragraph of a copy whose source's paragraphs share a word", async () => {
  const file = written("Saggar crew.pptx", deck(SETTER));
  expect((await ao("open", file)).exit).toBe(0);
  pieceAdded(file, 1, "rounded rectangle · x 4.50 y 2.30 w 3.00 h 1.00\n  **Wedger**\n  Wedger setter");
  const out = (await ao("save", file)).text;
  expect(out).not.toContain("Not written");
  expect(out).not.toMatch(/is a shape|this call takes/u);
  expect(parasOf(file, "Wedger")).toEqual(["Wedger 1600", "Wedger setter 1200"]);
  expect(parasOf(file, "Saggar setter")).toEqual(["Saggar 1600", "Saggar setter 1200"]);
});

it("writes the second paragraph of a cell whose paragraphs share a word", async () => {
  const rows = [
    ["Hand", "Turn"],
    ["Saggar", "Early"],
  ];
  const hands: GPiece = { kind: "table", name: "Grid 2", box: box(1, 2, 8, 1.6), rows };
  const cell = /<a:p>(?:(?!<a:p>).)*?<a:t>Saggar<\/a:t>.*?<\/a:p>/su;
  const bytes = partsRewritten(
    deck(hands),
    (d) => [d.slides[0]?.part].filter((p) => p !== undefined),
    (xml) => xml.replace(cell, (p) => `${p}${p.replace("Saggar", "Saggar setter")}`),
  );
  const file = written("Saggar hands.pptx", bytes);
  expect((await ao("open", file)).exit).toBe(0);
  edit(file, 1, /Saggar ¶ Saggar setter/u, (l) => l.replace("Saggar setter", "Wedger setter"));
  const out = (await ao("save", file)).text;
  expect(out).not.toContain("Not written");
  expect(out).not.toMatch(/is a table cell|this call takes/u);
  expect(parasOf(file, "Wedger", "a:tc").map((p) => p.replace(/ \S+$/u, ""))).toEqual([
    "Saggar",
    "Wedger setter",
  ]);
});
