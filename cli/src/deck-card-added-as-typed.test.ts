// A card added to a row of cards that stands, typed as the `pieces` line that made them takes one, `- heading: words`
// over `text: words`, after the group's last line, which is an arrow's where arrows join them: the row takes one more
// card in the look of its last, with the words alone, and an arrow to it. An icon is named, and nothing is written.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";
import { deckPart } from "./testing/small-deck.ts";

afterEach(removeCopies);

/** A deck whose slide 2 holds three cards in a row, `how` they are made. */
async function plots(how: string): Promise<string> {
  const file = written("Plots.pptx", new Uint8Array());
  rmSync(file);
  await ao("new", file);
  const cards = ["Sow", "Weed", "Lift"].flatMap((h) => [`  - heading: ${h}`, "    text: Two rows"]);
  const lines = ['# slide · layout "Title Only"', "title: Three steps", `pieces · row${how} · x 0.60 y 1.85 w 12.00 h 1.80`, ...cards];
  writeFileSync(join(`${file}.ao`, "slides", "01a.md"), `${lines.join("\n")}\n`);
  const s = await ao("save", file);
  expect(s.exit, s.text).toBe(0);
  return file;
}

/** The lines put after the group's last, before the notes; then a save. */
async function added(file: string, ...lines: readonly string[]): Promise<{ readonly exit: number; readonly text: string }> {
  const path = slidePath(file, 2);
  writeFileSync(path, readFileSync(path, "utf8").replace(/^notes/mu, () => `${lines.join("\n")}\nnotes`));
  return ao("save", file);
}

const xml = (file: string): string => deckPart(file, "/ppt/slides/slide2.xml");
const words = (file: string): string[] => [...xml(file).matchAll(/<a:t>([^<]*)/gu)].map((m) => m[1] ?? "");
const arrows = (file: string): number => xml(file).match(/<p:cxnSp>/gu)?.length ?? 0;

describe("a card typed as a pieces line takes one, under a group of cards", () => {
  it.each([
    ["with arrows between them", " · join arrow", 3],
    ["with none", "", 0],
  ])("goes in after the last, %s", async (_, how, joins) => {
    const file = await plots(how);
    const s = await added(file, "  - heading: Store", "    text: In sand");
    expect(s.exit, s.text).toBe(0);
    expect(words(file)).toEqual(expect.arrayContaining(["Lift", "Store", "In sand"]));
    expect(words(file).join(" ")).not.toMatch(/heading|text:/u);
    expect(readFileSync(slidePath(file, 2), "utf8")).toMatch(/\*\*Store\*\*/u);
    expect(arrows(file)).toBe(joins);
    expect((await ao("save", file)).text).toMatch(/^Nothing to save/u);
  });

  it("is refused with an icon, by that word", async () => {
    const file = await plots("");
    const s = await added(file, "  - icon: home", "    heading: Store", "    text: In sand");
    expect(s.exit, s.text).toBe(1);
    expect(s.text).toMatch(/takes no `icon:`: leave that line out/u);
    expect(words(file)).not.toContain("Store");
  });
});
