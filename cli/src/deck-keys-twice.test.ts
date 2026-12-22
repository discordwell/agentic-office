// A piece of a `pieces` block typed with a second label, heading or figure: one of the key the piece starts with is the
// next piece, its dash left out, unless it follows the first at once, and any other a bold line of the piece's text. The block was refused whole for it, and
// a placeholder its pieces took the place of came back empty.
import { rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { ao } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";
import { deckPart } from "./testing/small-deck.ts";

afterEach(removeCopies);

/** A new slide of one row of pieces with these lines, once saved: each shape's paragraphs, the title's left out. */
async function row(...items: readonly string[]) {
  const file = written("Trellis plan.pptx", new Uint8Array());
  rmSync(file);
  await ao("new", file);
  writeFileSync(join(`${file}.ao`, "slides/01a.md"), ['# slide · layout "Title Only"', "title: The beans", "pieces · row", ...items, ""].join("\n"));
  const out = await ao("save", file);
  const xml = out.exit === 0 ? deckPart(file, "/ppt/slides/slide2.xml") : "";
  const shapes = [...xml.matchAll(/<p:sp>.*?<\/p:sp>/gsu)].map(([s]) =>
    [...s.matchAll(/<a:p>.*?<\/a:p>/gsu)].map(([p]) => ({
      words: [...p.matchAll(/<a:t>([^<]*)</gu)].map((t) => t[1]).join(""),
      bold: /<a:rPr[^>]* b="1"/u.test(p),
    })),
  );
  return { ...out, shapes: shapes.map((ps) => ps.filter((p) => p.words !== "")).filter((ps) => ps.length > 0 && ps[0]?.words !== "The beans") };
}

it("a second one of the key a piece starts with is the next piece", async () => {
  const { exit, text, shapes } = await row("  - label: May", "    heading: Sow them", "    label: June", "    text: Tie them to the canes", "  - label: July", "    text: Pick them");
  expect(exit, text).toBe(0);
  expect(text).toContain("`label: June` is read as `- label: June`");
  const cards = shapes.map((ps) => ps.map((p) => p.words));
  expect(cards).toContainEqual(["May", "Sow them"]);
  expect(cards).toContainEqual(["June", "Tie them to the canes"]);
  expect(cards).toContainEqual(["July", "Pick them"]);
});

it("a second one of another key is a bold line of the piece's text, where it stands", async () => {
  const { exit, text, shapes } = await row("  - heading: Runner beans", "    label: Cost", "    text: Four pounds a packet", "    label: Risk", "    text: A late frost", "  - heading: Broad beans", "    text: Sown in the autumn");
  expect(exit, text).toBe(0);
  expect(text).toContain("`label: Risk` is read as `text: **Risk**`");
  const card = shapes.find((ps) => ps.some((p) => p.words === "Runner beans"));
  expect(card?.map((p) => p.words)).toEqual(["Runner beans", "Cost", "Four pounds a packet", "Risk", "A late frost"]);
  expect(card?.find((p) => p.words === "Risk")?.bold).toBe(true);
  expect(card?.find((p) => p.words === "A late frost")?.bold).toBe(false);
});

it("the key a piece starts with typed twice in a row is a line of the one piece", async () => {
  const { exit, text, shapes } = await row("  - stat: 40 canes", "    stat: ten a row", "    label: To cut", "  - stat: 6 rows", "    label: To dig");
  expect(exit, text).toBe(0);
  expect(text).toContain("`stat: ten a row` is read as `text: **ten a row**`");
  const card = shapes.find((ps) => ps.some((p) => p.words === "40 canes"));
  expect(card?.map((p) => p.words).toSorted()).toEqual(["40 canes", "To cut", "ten a row"]);
});
