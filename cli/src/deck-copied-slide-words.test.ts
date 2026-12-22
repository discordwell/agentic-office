// The words a copied slide's file changes are written on the line that changed and nowhere else: not in a longer
// number or word that holds the same characters, nor on another line of the same words. Words that hold a link or a
// mark are written too. The receipt names what the copy changed and no other line of the slide.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { box, type GPiece, type GRun } from "@agentic-office/bench/generator/pptx";
import { afterEach, expect, it } from "vitest";
import { wordsOnto } from "./deck/copy-words.ts";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";
import { savedDeck } from "./testing/foot.ts";
import { boxOf, smallDeck } from "./testing/small-deck.ts";

afterEach(removeCopies);

/** A text box of several runs. */
const runsOf = (name: string, y: number, ...runs: readonly GRun[]): GPiece => ({
  kind: "shape",
  name,
  textBox: true,
  box: box(1, y, 7, 0.6),
  body: { paras: [{ runs }] },
});

const TABLE: GPiece = {
  kind: "table",
  name: "Table 8",
  box: box(1, 5, 5, 0.8),
  rows: [
    ["Potter", "Shelf"],
    ["Quern", "4"],
  ],
};

const DECK = smallDeck("Kiln rota", [
  {
    layout: "Blank",
    pieces: [
      boxOf("TextBox 1", 0.5, "4"),
      boxOf("TextBox 2", 1.2, "2024 plan"),
      boxOf("TextBox 3", 1.9, "Fire for 14 days"),
      runsOf("TextBox 4", 2.6, { text: "Slip " }, { text: "kiln", italic: true }, { text: " 4 2027" }),
      runsOf("TextBox 5", 3.3, { text: "Read the " }, { text: "glaze notes", link: { url: "https://example.com/glaze" } }),
      boxOf("TextBox 6", 4, "raku pieces"),
      boxOf("TextBox 7", 4.5, "Quern"),
      TABLE,
    ],
    notes: ["Shelf 4 of kiln24."],
  },
]);

const card = (name: string, y: number, text: string, bold: boolean): GPiece => ({
  kind: "shape",
  name,
  geom: "roundRect",
  box: box(1, y, 3, 0.6),
  fill: { rgb: "E7E6E6" },
  body: { paras: [{ runs: [{ text, bold }] }] },
});

/** Each run of a slide's XML: whether it is bold, and its words. */
const runsIn = (xml: string): [boolean, string][] =>
  [...xml.matchAll(/<a:rPr([^>]*)>(?:(?!<\/a:r>).)*<a:t>([^<]*)</gsu)].map((m) => [/ b="1"/u.test(m[1] ?? ""), m[2] ?? ""]);

/** A slide's file without its anchors and its place in the deck. */
const linesOf = (text: string): string[] =>
  text
    .replace(/^(#.*? slide )\d+/u, "$1")
    .replace(/\{[a-z0-9]+\} ?/gu, "")
    .split("\n");

/** Slide 1's file copied to `01a.md` with each pair's first words made its second, once, and saved. */
async function copiedWith(deck: Uint8Array, ...pairs: readonly (readonly [string, string])[]) {
  const file = written("Kiln rota.pptx", deck);
  expect((await ao("open", file)).exit).toBe(0);
  const text = readFileSync(slidePath(file, 1), "utf8");
  const copy = pairs.reduce((t, [was, is]) => {
    expect(t).toContain(was);
    return t.replace(was, () => is);
  }, text);
  writeFileSync(join(`${file}.ao`, "slides", "01a.md"), copy);
  const saved = await ao("save", file);
  const changed = [...saved.text.matchAll(/"([^"]*)" → "([^"]*)"/gu)].map((m) => [m[1], m[2]]);
  return {
    file,
    exit: saved.exit,
    changed,
    asked: linesOf(copy),
    copy: linesOf(readFileSync(slidePath(file, 2), "utf8")),
    original: readFileSync(slidePath(file, 1), "utf8") === text,
  };
}

it.each([
  ["a number other numbers hold", [[": 4\n", ": 5\n"]], [["4", "5"]]],
  ["a number for a word", [[": 4\n", ": rope\n"]], [["4", "rope"]]],
  ["a box's words that a table's cell holds too", [[": Quern\n", ": Trug\n"]], [["Quern", "Trug"]]],
  ["two boxes of which one's old words are in the other's", [[": 4\n", ": 14\n"], ["14 days", "4 days"]], null],
  ["words beside a link", [["Read the [", "Skim the ["]], null],
  ["a word made bold", [["raku pieces", "raku **pieces**"]], null],
  ["words beside italic ones", [[" 4 2027", " 5 2027"]], null],
] as const)("writes %s on the copy's own line alone", async (_, pairs, receipt) => {
  const { exit, changed, asked, copy, original } = await copiedWith(DECK, ...pairs);
  expect(copy).toEqual(asked);
  expect({ exit, original }).toEqual({ exit: 0, original: true });
  if (receipt !== null) expect(changed).toEqual(receipt);
});

it("writes a bold card's new words bold, where the new slide's file shows its bold words without **", async () => {
  const deck = smallDeck("Kiln rota", [
    { layout: "Blank", pieces: [card("Card 1", 1, "Raku kiln", true)] },
    { layout: "Blank", pieces: [] },
  ]);
  const { file, exit, copy } = await copiedWith(deck, ["**Raku kiln**", "**Trug kiln**"]);
  expect({ exit, shown: copy.some((l) => l.endsWith(": Trug kiln")) }).toEqual({ exit: 0, shown: true });
  expect(savedDeck(file).deck.slides.map((s) => runsIn(savedDeck(file).xml(s.part)))).toEqual([
    [[true, "Raku kiln"]],
    [[true, "Trug kiln"]],
    [],
  ]);
});

it.each([
  ["Raku kiln", "Raku kiln", "**Raku kiln**", "**Raku kiln**"],
  ["Raku kiln", "Trug kiln", "**Raku kiln**", "**Trug kiln**"],
  ["Raku kiln", "Raku *kiln*", "**Raku kiln**", "**Raku *kiln***"],
  ["• **Raku** kiln", "• **Trug** kiln", "• ***Raku** kiln*", "• ***Trug** kiln*"],
  [": **Raku kiln**", ": **Trug kiln**", ": Raku kiln", ": Trug kiln"],
  [": **Raku kiln**", ": Raku kiln", ": Raku kiln", ": Raku kiln"],
  ["Raku kiln", "Raku kiln", "Glaze kiln", "Glaze kiln"],
  ["Raku kiln", "Trug kiln", "*Trug kiln*", "*Trug kiln*"],
])("lays %s made %s on %s as %s", (was, mine, now, laid) => {
  expect(wordsOnto(was, mine, now)).toBe(laid);
});
