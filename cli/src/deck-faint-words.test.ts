// Words whose colour is too close to what is behind them, under 3 to 1 for large words and 4.5 to 1 for small ones:
// deck.md names the deck's in one line, whatever set them, and a piece has a ⚑ only where a save coloured it so.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { box, writePptx, type GPiece, type GSlide } from "@agentic-office/bench/generator/pptx";
import { afterEach, expect, it } from "vitest";
import { ao, edit, pieceAdded, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const TEAL = "22AC9F";
const HARD = /hard to read/u;

const title = (text: string): GPiece => ({
  kind: "shape",
  name: "Title 1",
  ph: { type: "title", idx: 0 },
  body: { paras: [{ runs: [{ text }] }] },
});

/** The slide's number in white, 12 pt, on a chip in the titles' colour. */
const number = (n: number): GPiece[] => [
  { kind: "shape", name: "Chip 8", box: box(12.2, 6.9, 0.6, 0.4), fill: { slot: "tx2" } },
  {
    kind: "shape",
    name: "Number 9",
    ph: { type: "sldNum", idx: 12 },
    box: box(12.2, 6.9, 0.6, 0.4),
    body: { paras: [{ runs: [{ text: `${n}`, field: "slidenum", size: 12, color: { rgb: "FFFFFF" } }] }] },
  },
];

const words = (text: string, y: number, color: string): GPiece => ({
  kind: "shape",
  name: "TextBox 4",
  textBox: true,
  box: box(0.92, y, 6, 0.6),
  body: { paras: [{ runs: [{ text, size: 20, color: { rgb: color } }] }] },
});

/** Three slides with teal titles from the master and white numbers on teal; white words on a pale picture on the last. */
function deck(): string {
  const slide = (n: number, name: string, more: readonly GPiece[]): GSlide => ({
    layout: "Title Only",
    pieces: [title(name), ...more, ...number(n)],
  });
  return written(
    "Thwart.pptx",
    writePptx({
      title: "Thwart",
      theme: {
        name: "Office",
        colors: {
          dk1: "000000",
          lt1: "FFFFFF",
          dk2: TEAL,
          lt2: "E7E6E6",
          accent1: "1F4E79",
          accent2: "C55A11",
          accent3: "A5A5A5",
          accent4: "FFC000",
          accent5: "5B9BD5",
          accent6: "70AD47",
          hlink: "0563C1",
          folHlink: "954F72",
        },
        major: "Calibri",
        minor: "Calibri",
      },
      sectionTitleSize: 40,
      slides: [
        slide(1, "Thwart by thwart", [words("Rowers sit on the third", 2.4, "000000")]),
        slide(2, "Rowlock wear", [words("Oars rub at the pin", 2.4, "000000")]),
        slide(3, "Bilge water", [
          { kind: "picture", name: "Picture 3", box: box(0.92, 2.2, 8, 3), media: 0, alt: "a pale wall" },
          words("Lamps lit from six", 3, "FFFFFF"),
        ]),
      ],
      charts: [],
      media: [{ w: 80, h: 30, bands: ["F0F0F0"] }],
    }),
  );
}

const deckMd = (file: string): string[] => readFileSync(join(`${file}.ao`, "deck.md"), "utf8").split("\n");
const flagsOn = (file: string, n: number): string[] =>
  readFileSync(slidePath(file, n), "utf8").split("\n").filter((l) => HARD.test(l)).map((l) => l.trim());

it("names the colours a deck's words are hard to read in once, in deck.md, and flags no piece it came with", async () => {
  const file = deck();
  await ao("open", file);
  expect(deckMd(file).filter((l) => HARD.test(l))).toEqual([
    "Words hard to read by their colour, under 4.5 to 1 against what is behind them, or 3 to 1 at 18 pt, or 14 pt bold, and over: " +
      `titles ${TEAL} on FFFFFF (2.8 to 1) on slides 1-3; slide numbers FFFFFF on ${TEAL} (2.8 to 1) on slides 1-3. ` +
      "Mend those your saves made; leave the deck's own as they are unless the request asks for it.",
  ]);
  expect([1, 2, 3].flatMap((n) => flagsOn(file, n))).toEqual([]);
});

it("flags a piece a save colours so, with the line that mends it", async () => {
  const file = deck();
  await ao("open", file);
  edit(file, 1, /Rowers sit/u, (l) => l.replace(/ · words \S+ on [^\s:]+|(?=: Rowers)/u, " · words tx2 on FFFFFF"));
  pieceAdded(file, 2, "text box · x 0.92 y 4.00 w 6.00 h 0.60 · words lt1 on tx2: Jackets hang by the door");
  const saved = await ao("save", file);
  expect(saved.exit).toBe(0);
  const flag = (ground: string): string =>
    "⚑ these words are hard to read, at 2.8 to 1 against what is behind them where 3 to 1 is the least for words this " +
    `large: write \`words tx1 on ${ground}\` in its line`;
  expect([1, 2].map((n) => flagsOn(file, n))).toEqual([[flag("FFFFFF")], [flag("tx2")]]);
  expect(saved.text.split("\n").filter((l) => HARD.test(l)).length).toBe(2);
  edit(file, 1, /Rowers sit/u, (l) => l.replace(/words \S+ on [^\s:]+/u, "words tx1 on FFFFFF"));
  edit(file, 2, /Jackets hang/u, (l) => l.replace(/words \S+ on [^\s:]+/u, "words tx1 on tx2"));
  expect((await ao("save", file)).exit).toBe(0);
  expect([1, 2].flatMap((n) => flagsOn(file, n))).toEqual([]);
});

it("says in the answer which words a theme's new colours leave hard to read", async () => {
  const file = deck();
  await ao("open", file);
  const theme = join(`${file}.ao`, "theme.md");
  const recoloured = readFileSync(theme, "utf8").replace(`dk2 ${TEAL}`, "dk2 F4C430");
  writeFileSync(theme, recoloured);
  const saved = await ao("save", file);
  expect(saved.exit).toBe(0);
  const line = recoloured.split("\n").findIndex((l) => l.startsWith("colours: ")) + 1;
  expect(saved.text.split("\n").filter((l) => HARD.test(l))).toEqual([
    `- theme.md line ${line}: ⚑ in these colours some words are hard to read, at under 3 to 1 against what is behind them, or ` +
      "4.5 to 1 where they are small: titles F4C430 on FFFFFF (1.6 to 1) on slides 1-3; slide numbers FFFFFF on F4C430 (1.6 to 1) " +
      "on slides 1-3: write a colour here that stands out more, or, where it must stay, `words tx1 on …` in those pieces' lines",
  ]);
  expect(saved.text).not.toContain("No fault new since ao open");
});
