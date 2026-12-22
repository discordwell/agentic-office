// A new deck given one colour for its dark slides and its accent1, as a person asks for one colour of their own: the
// cards on a dark slide are still seen, the save names the pair at theme.md's line with the colour to write, and the
// small words at the foot of a cream slide read.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { ao } from "./testing/deck-folder.ts";
import { removeCopies } from "./testing/files.ts";
import { newDeck, slideOf } from "./testing/new-deck.ts";

afterEach(removeCopies);

const CARDS = '# slide · layout "Closing"\ntitle: What you can do\ncontent: pieces · column\n  - heading: Lend a hand\n    text: On the first Saturday\n  - heading: Lend a barrow\n    text: Any size will do\n';
const LIST = '# slide · layout "Title and Content"\ntitle: The orchard wall\ncontent:\n  • Forty yards of it lean\n';

/** The theme's colours with these slots changed. */
function colours(file: string, to: Readonly<Record<string, string>>): void {
  const path = join(`${file}.ao`, "theme.md");
  const set = (line: string): string =>
    Object.entries(to).reduce((l, [slot, hex]) => l.replace(new RegExp(`(?<= ${slot} )[0-9A-F]{6}`, "u"), hex), line);
  writeFileSync(path, readFileSync(path, "utf8").replace(/^colours: .*$/mu, set));
}

/** A new deck of a list and a closing slide with cards, its theme's colours changed before the save that makes them. */
async function made(to: Readonly<Record<string, string>>): Promise<{ readonly file: string; readonly text: string }> {
  const { file } = await newDeck();
  colours(file, to);
  writeFileSync(join(`${file}.ao`, "deck.md"), readFileSync(join(`${file}.ao`, "deck.md"), "utf8").replace(/^footer:.*$/mu, "footer: Orchard wall"));
  writeFileSync(join(`${file}.ao`, "slides/01a.md"), LIST);
  writeFileSync(join(`${file}.ao`, "slides/01b.md"), CARDS);
  return { file, text: (await ao("save", file)).text };
}

const PLUM = "4A1F3D";

it("draws the cards of a dark slide in a light colour where accent1 is the slide's own", async () => {
  const { file } = await made({ dk2: PLUM, accent1: PLUM });
  const cards = slideOf(file, 3).slide.pieces.flatMap((p) => p.children).filter((p) => p.geometry === "roundRect");
  expect(cards.map((c) => /bg2|lt2/u.test(JSON.stringify(c.fill)))).toEqual([true, true]);
});

it("names the pair with the colour to write, and says nothing once it is written", async () => {
  const { file, text } = await made({ dk2: PLUM, accent1: PLUM });
  const said = /^- theme\.md line \d+: ⚑ dk2 and accent1 are nearly one colour, .*: write `accent1 ([0-9A-F]{6})` on this line, a lighter one of its hue$/mu.exec(text);
  expect(said?.[1]).toBeDefined();
  colours(file, { accent1: said?.[1] ?? "" });
  expect((await ao("save", file)).text).not.toContain("nearly one colour");
});

it("says nothing of colours that stand apart", async () => {
  const { text } = await made({ dk2: PLUM, accent1: "8C4A74" });
  expect(text).not.toContain("nearly one colour");
});

it("has no ⚑ on the footer and the slide number of a cream slide", async () => {
  const { text } = await made({ lt1: "F7F1E1", dk1: "1F2A22" });
  expect(text).toContain("The footer is on slide");
  expect(text).not.toContain("hard to read");
});
