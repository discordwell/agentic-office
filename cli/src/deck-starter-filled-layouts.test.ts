// The layouts of a deck made from nothing fill their slide with the few plain lines such a slide gets: an agenda's list
// beside its title down the left, one large figure and what it means on a dark block, and what a closing slide asks
// beside its title. None ends half way down, their words read on their grounds, and they are written by name as before.
import { readFileSync } from "node:fs";
import { afterEach, expect, it } from "vitest";
import { slidePath } from "./testing/deck-folder.ts";
import { removeCopies } from "./testing/files.ts";
import { newDeck } from "./testing/new-deck.ts";

afterEach(removeCopies);

const slide = (layout: string, title: string, ...lines: string[]): string =>
  [`# slide · layout "${layout}"`, `title: ${title}`, "content:", ...lines].join("\n");

it("an agenda, a large figure and a closing slide of a few plain lines each fill their slide and read on it", async () => {
  const { file, saved } = await newDeck(
    slide("Agenda", "Agenda", "  1. The clay", "  2. The kiln", "  3. The sale"),
    slide("Big Number", "One pot in three cracks", "  34%", "takeaway: Counted over the summer. We aim for one in ten."),
    slide("Closing", "We ask you to", "  1. Buy the second kiln", "  2. Hire one more hand"),
  );
  const words = [2, 3, 4].map((n) =>
    [...readFileSync(slidePath(file, n), "utf8").matchAll(/^\{\w+\} (\w+) .*?(?: · words (\w+ on \w+))?(?: ·.*)?$/gmu)]
      .map((m) => m[1])
      .filter((label) => label !== "slide"),
  );
  expect({ written: saved.includes("Not written"), empty: saved.includes("stand empty"), flags: saved.includes("⚑"), words }).toEqual({
    written: false,
    empty: false,
    flags: false,
    words: [
      ["title", "content"],
      ["title", "content", "takeaway"],
      ["title", "content"],
    ],
  });
});
