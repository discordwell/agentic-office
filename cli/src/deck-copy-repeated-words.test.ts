// A card whose paragraphs repeat a word ("40", "40 last year", "Goal 40"), copied by a new line of its kind with words
// of its own: each paragraph of the copy holds the words its line gives it, and none takes another's, though the words
// an earlier paragraph is given hold the ones a later paragraph's edit quotes. A table cell of such paragraphs, edited,
// is written the same way.
import { readFileSync } from "node:fs";
import { box, writePptx, type GPiece } from "@agentic-office/bench/generator/pptx";
import { DEFAULT_LIMITS, openPackage, partXml } from "@agentic-office/service/core";
import { afterEach, expect, it } from "vitest";
import { ao, edit, pieceAdded } from "./testing/deck-folder.ts";
import { partsRewritten } from "./testing/decks.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const THEME = {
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
};

/** A deck of one slide for each piece, under a title. */
const deck = (pieces: readonly GPiece[]): Uint8Array =>
  writePptx({
    title: "Slipware",
    theme: THEME,
    sectionTitleSize: 40,
    slides: pieces.map((piece) => ({
      layout: "Title Only",
      pieces: [
        {
          kind: "shape",
          name: "Title 1",
          ph: { type: "title", idx: 0 },
          body: { paras: [{ runs: [{ text: "Slipware" }] }] },
        },
        piece,
      ],
    })),
    charts: [],
    media: [],
  });

const card = (paras: readonly string[]): GPiece => ({
  kind: "shape",
  name: "Card 2",
  geom: "roundRect",
  box: box(1, 2, 3.6, 1.8),
  fill: { rgb: "F2E6D9" },
  body: { paras: paras.map((text, k) => ({ runs: [{ text, size: 18 - 2 * k }] })) },
});

/** The words of each paragraph of the last `tag` of slide n that holds any. */
function parasOf(file: string, n: number, tag = "p:sp"): string[] {
  const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["presentation"]);
  const read = opened.ok ? partXml(opened.doc, `/ppt/slides/slide${n}.xml`) : null;
  const xml = read?.ok === true ? read.xml.text : "";
  const piece = [...xml.matchAll(new RegExp(`<${tag}\\b[^>]*>.*?</${tag}>`, "gsu"))].at(-1)?.[0] ?? "";
  return [...piece.matchAll(/<a:p>.*?<\/a:p>/gsu)].map((p) =>
    [...p[0].matchAll(/<a:t>([^<]*)<\/a:t>/gu)].map((t) => t[1] ?? "").join(""),
  );
}

const CARDS: readonly { readonly holds: readonly string[]; readonly asked: readonly string[] }[] = [
  { holds: ["40", "40 last year", "Goal 40"], asked: ["55", "48 last year", "Goal 60"] },
  { holds: ["Trug", "Trug minder", "Trug clerk"], asked: ["Luff", "Barge minder", "Weir clerk"] },
  // The first paragraph is given a word the second paragraph's edit quotes.
  { holds: ["fire", "slip", "pack"], asked: ["slip", "fire", "fire slip"] },
  { holds: ["Phase one", "Phase one", "Phase one", "Phase one"], asked: ["Phase two", "Phase two", "Phase two", "Phase two"] },
];

it("gives each paragraph of a copied card the words its line gives it, where the card's paragraphs repeat a word", async () => {
  const file = written("Slipware.pptx", deck(CARDS.map((c) => card(c.holds))));
  expect((await ao("open", file)).exit).toBe(0);
  CARDS.forEach((c, i) => {
    const words = c.asked.map((t) => `\n  ${t}`).join("");
    pieceAdded(file, i + 1, `rounded rectangle · x 6.00 y 2.00 w 3.60 h 1.80${words}`);
  });
  const out = await ao("save", file);
  expect(out.text).not.toMatch(/Not written|this call takes/u);
  expect(CARDS.map((_, i) => parasOf(file, i + 1))).toEqual(CARDS.map((c) => [...c.asked]));
});

it("gives each paragraph of a table cell the words its line gives it, where the paragraphs repeat a word", async () => {
  const rows = [
    ["Stage", "Count"],
    ["Bisque", "40"],
  ];
  const grid: GPiece = { kind: "table", name: "Grid 2", box: box(1, 2, 8, 1.6), rows };
  const cell = /<a:p>(?:(?!<a:p>).)*?<a:t>40<\/a:t>.*?<\/a:p>/su;
  const bytes = partsRewritten(
    deck([grid]),
    (d) => [d.slides[0]?.part].filter((p) => p !== undefined),
    (xml) => xml.replace(cell, (p) => ["40", "40 last year", "Goal 40"].map((t) => p.replace("40", t)).join("")),
  );
  const file = written("Slipware counts.pptx", bytes);
  expect((await ao("open", file)).exit).toBe(0);
  edit(file, 1, /40 ¶ 40 last year ¶ Goal 40/u, (l) =>
    l.replace("40 ¶ 40 last year ¶ Goal 40", "55 ¶ 48 last year ¶ Goal 60"),
  );
  const out = await ao("save", file);
  expect(out.text).not.toMatch(/Not written|this call takes/u);
  expect(parasOf(file, 1, "a:tc")).toEqual(["55", "48 last year", "Goal 60"]);
});
