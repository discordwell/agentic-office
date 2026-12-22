// A slide's file copied to a new name copies the slide as it is: its faces, sizes, alignments, colours and places stay,
// also where ao says otherwise of the new slide than of the one it copies, since a look that stands twice counts
// twice. A line the copy leaves as it was asks nothing of the new slide: the footer deck.md sets in the same save is
// on it as on every other, and numbers it takes off stay off. What the copy does change is written.
import { copyFileSync, readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { box, writePptx, type GPiece } from "@agentic-office/bench/generator/pptx";
import { afterEach, expect, it } from "vitest";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";
import { deckLineSet, deckOf, footOf, pointSlide, savedDeck } from "./testing/foot.ts";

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

const title = (text: string): GPiece => ({
  kind: "shape",
  name: "Title 1",
  ph: { type: "title", idx: 0 },
  body: { paras: [{ runs: [{ text }] }] },
});

const words = (name: string, x: number, y: number, text: string, look: object = {}): GPiece => ({
  kind: "shape",
  name,
  textBox: true,
  box: box(x, y, 3, 0.6),
  body: { paras: [{ runs: [{ text, ...look }] }] },
});

const ROWS = [
  ["Stage", "Potter"],
  ["Bisque", "Quern"],
  ["Raku", "Trug"],
];

/** A slide of `pieces` under a title, and one more that holds a box in a face of its own. */
const deck = (pieces: readonly GPiece[]): Uint8Array =>
  writePptx({
    title: "Kiln rota",
    theme: THEME,
    sectionTitleSize: 40,
    slides: [
      { layout: "Title Only", pieces: [title("Kiln rota"), ...pieces] },
      {
        layout: "Title Only",
        pieces: [title("Glaze rota"), words("TextBox 2", 7, 2, "Ash glaze", { font: "Georgia", bold: true })],
      },
    ],
    charts: [],
    media: [],
  });

/** Every place, size, colour, face, weight and alignment slide n of the saved file sets, in order. */
function looksOf(file: string, n: number): string[] {
  const { deck: d, xml } = savedDeck(file);
  const slide = d.slides[n - 1];
  if (slide === undefined) throw new Error(`no slide ${n}`);
  const set = /<a:off [^>]*>|<a:ext c[^>]*>|\b(?:sz|b|algn|typeface)="[^"]*"|Clr val="[^"]*"/gu;
  return [...xml(slide.part).matchAll(set)].map((m) => m[0]);
}

/** Slide 1's file copied to `01a.md`, its text by `to`, and saved. */
async function copiedBy(file: string, to: (text: string) => string = (t) => t): Promise<string> {
  expect((await ao("open", file)).exit).toBe(0);
  const text = readFileSync(slidePath(file, 1), "utf8");
  writeFileSync(join(`${file}.ao`, "slides", "01a.md"), to(text));
  const saved = await ao("save", file);
  expect(saved.exit).toBe(0);
  return saved.text;
}

it.each([
  ["changes no word", "Under it"],
  ["changes the words a table covers", "Under the table"],
])("keeps the face and colours of its boxes on a copy that %s", async (_, under) => {
  const table: GPiece = { kind: "table", name: "Table 3", box: box(1, 2, 5, 1.2), rows: ROWS };
  const file = written(
    "Kiln rota.pptx",
    deck([
      words("TextBox 2", 2, 2.2, "Under it"),
      table,
      words("TextBox 4", 7, 2, "Tin glaze", { font: "Georgia", bold: true }),
      words("TextBox 5", 7, 4, "Slip glaze", { color: { rgb: "7A1F2B" } }),
      words("TextBox 6", 7, 5, "Salt glaze"),
    ]),
  );
  const said = await copiedBy(file, (t) => t.replace(/: Under it$/mu, `: ${under}`));
  expect(looksOf(file, 2)).toEqual(looksOf(file, 1));
  expect(said).not.toMatch(/put back|ot written/u);
  expect(readFileSync(slidePath(file, 2), "utf8")).toContain(`: ${under}\n`);
});

it("keeps a card in the deck's own face where the copy gives it longer words beside a box in another", async () => {
  const card: GPiece = {
    kind: "shape",
    name: "Card 3",
    geom: "roundRect",
    box: box(1, 2, 1.6, 1.4),
    fill: { rgb: "E7E6E6" },
    body: { paras: [{ runs: [{ text: "Raku" }] }] },
  };
  const file = written("Kiln rota.pptx", deck([words("TextBox 2", 7, 2, "Tin glaze", { font: "Georgia", bold: true }), card]));
  const longer = "Raku and the long slow cooling that follows it in the sand";
  const said = await copiedBy(file, (t) => t.replace(/: Raku$/mu, `: ${longer}`));
  expect(looksOf(file, 2)).toEqual(looksOf(file, 1));
  expect(said).not.toMatch(/put back|ot written/u);
});

it("gives a copied slide the footer deck.md sets in the same save, and its own where the copy writes one", async () => {
  const file = await deckOf("Slip rota.pptx", [pointSlide("Slip rota"), pointSlide("Glaze rota")]);
  deckLineSet(file, "footer", "Pottery bench, spring");
  expect((await ao("save", file)).exit).toBe(0);
  copyFileSync(slidePath(file, 2), join(`${file}.ao`, "slides", "02a.md"));
  writeFileSync(
    join(`${file}.ao`, "slides", "03a.md"),
    readFileSync(slidePath(file, 3), "utf8").replace("Pottery bench, spring", "Glaze bench alone"),
  );
  deckLineSet(file, "footer", "Pottery bench, autumn");
  const saved = await ao("save", file);
  expect(saved.exit).toBe(0);
  expect(footOf(file).map((s) => s.footer)).toEqual([
    footOf(file)[0]?.footer,
    "Pottery bench, autumn",
    "Pottery bench, autumn",
    "Pottery bench, autumn",
    "Glaze bench alone",
  ]);
});

it("takes the numbers off a copied slide too, where deck.md takes them off in the save that adds a line to it", async () => {
  const file = await deckOf("Slip rota.pptx", [pointSlide("Slip rota"), pointSlide("Glaze rota")]);
  deckLineSet(file, "slide numbers", "on");
  await ao("save", file);
  const text = readFileSync(slidePath(file, 2), "utf8");
  writeFileSync(join(`${file}.ao`, "slides", "02a.md"), text.replace(/^( {2}.*by dusk)$/mu, "$1\n  • Slip by dawn"));
  deckLineSet(file, "slide numbers", "off");
  const saved = await ao("save", file);
  expect(saved.exit).toBe(0);
  expect(footOf(file).map((s) => s.number)).toEqual([null, null, null, null]);
  expect(readFileSync(slidePath(file, 3), "utf8")).toMatch(/Slip rota by dusk\n {2}\{[a-z0-9]+\} (?:• )?Slip by dawn\n/u);
});
