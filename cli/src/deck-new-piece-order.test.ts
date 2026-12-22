// A slide's pieces are drawn in the order of their lines, back to front, whatever one save makes, copies and moves at
// once: a copied shape, a text box, a table or a chart is drawn where its line stands though other lines move too.
import { readFileSync, writeFileSync } from "node:fs";
import { box, type GPiece } from "@agentic-office/bench/generator/pptx";
import { afterEach, expect, it } from "vitest";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";
import { boxOf, deckPart, smallDeck, titleOf } from "./testing/small-deck.ts";

afterEach(removeCopies);

const card = (name: string, x: number, text: string): GPiece => ({
  kind: "shape",
  name,
  geom: "roundRect",
  box: box(x, 4, 2.2, 1.2),
  fill: { rgb: "F2E6D9" },
  body: { paras: [{ runs: [{ text }] }] },
});

const pieces = [titleOf("Kiln"), boxOf("TextBox 2", 2, "Trug"), card("Card 3", 1, "Bisque"), card("Card 4", 4, "Raku")];
const TEXT = "text box · x 8.00 y 3.00 w 3.00 h 0.60: Slip";
const TABLE = "table · x 8.00 y 4.00 w 3.00 h 0.80\n  | Load | Day |\n  | Glaze | Friday |";
const COPY = "rounded rectangle · x 8.00 y 5.50 w 2.20 h 1.20: Saggar";
const CHART = 'chart column · x 7.00 y 2.00 w 5.00 h 3.00\n  title: Quern\n  categories: North · South\n  series "Loads": 3 · 5\n  alt: Loads';

/** The first word of each of slide 1's pieces in the saved file, back to front; a chart's by its alt text. */
const drawn = (file: string): string[] =>
  [...deckPart(file, "ppt/slides/slide1.xml").matchAll(/<p:(sp|graphicFrame)>.*?<\/p:\1>/gsu)].map(
    (m) => /<a:t>(\w+)/u.exec(m[0])?.[1] ?? /descr="(\w+)/u.exec(m[0])?.[1] ?? "",
  );

/** Slide 1's piece lines put as `order` says: a word of a standing piece's line, or a new piece's lines. */
async function put(...order: string[]): Promise<string> {
  const file = written("Kiln.pptx", smallDeck("Kiln", [{ layout: "Title Only", pieces }]));
  await ao("open", file);
  const path = slidePath(file, 1);
  const lines = readFileSync(path, "utf8").split("\n");
  const own = (word: string): string | undefined => lines.find((l) => l.startsWith("{") && l.endsWith(`: ${word}`));
  const from = lines.findIndex((l) => l.startsWith("{"));
  const to = lines.findLastIndex((l) => ["Kiln", "Trug", "Bisque", "Raku"].some((w) => own(w) === l));
  lines.splice(from, to - from + 1, ...order.map((x) => own(x) ?? x));
  writeFileSync(path, lines.join("\n"));
  const saved = await ao("save", file);
  expect(saved.exit, saved.text).toBe(0);
  expect((await ao("save", file)).text).toMatch(/^Nothing to save/u);
  return file;
}

it.each([
  ["a copied shape beside a line moved down", ["Kiln", "Bisque", COPY, "Raku", "Trug"], ["Kiln", "Bisque", "Saggar", "Raku", "Trug"]],
  ["a copied shape beside a line moved up", ["Kiln", "Raku", COPY, "Trug", "Bisque"], ["Kiln", "Raku", "Saggar", "Trug", "Bisque"]],
  ["a new text box between two cards", ["Kiln", "Trug", "Bisque", TEXT, "Raku"], ["Kiln", "Trug", "Bisque", "Slip", "Raku"]],
  ["a new text box last beside a line moved", ["Kiln", "Bisque", "Trug", "Raku", TEXT], ["Kiln", "Bisque", "Trug", "Raku", "Slip"]],
  ["a new table behind every piece but the title", ["Kiln", TABLE, "Trug", "Bisque", "Raku"], ["Kiln", "Load", "Trug", "Bisque", "Raku"]],
  ["a new chart, box, copy and table among lines moved", ["Kiln", CHART, "Raku", TEXT, COPY, "Trug", TABLE, "Bisque"], ["Kiln", "Loads", "Raku", "Slip", "Saggar", "Trug", "Load", "Bisque"]],
  ["new pieces after every other in their lines' order", ["Kiln", "Trug", "Bisque", "Raku", CHART, TEXT, TABLE], ["Kiln", "Trug", "Bisque", "Raku", "Loads", "Slip", "Load"]],
])("draws %s where its line stands", async (_, order, back) => {
  const file = await put(...order);
  expect(drawn(file)).toEqual(back);
});
