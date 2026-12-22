// deck.md's second line says how long the speaker notes are, in words and in minutes aloud at 140 words a minute, and
// names a slide that holds far more than the others; a save that writes notes says the same, and one that does not is
// silent. Chinese and Japanese are counted by their signs.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { removeCopies } from "./testing/files.ts";
import { newDeck } from "./testing/new-deck.ts";

afterEach(removeCopies);

const slide = (title: string, notes: string | null): string =>
  `# slide · layout "Title and Content"\ntitle: ${title}\ncontent:\n- One ferry a day\n- Two in summer${notes === null ? "" : `\nnotes:\n  ${notes}`}`;
const words = (n: number): string => Array.from({ length: n }, () => "tide").join(" ");
const second = (file: string): string | undefined => readFileSync(join(`${file}.ao`, "deck.md"), "utf8").split("\n")[1];

it("says the words and the minutes of the notes, and names the slide that holds most of them", async () => {
  const { file, saved } = await newDeck(slide("The ferry", words(80)), slide("The pier", words(700)), slide("The dunes", words(60)));
  expect(second(file)).toBe("4 slides · notes on 3 slides, 840 words, about 6 min aloud (slide 3: 700)");
  expect(saved.split("\n")).toContain("The deck now has notes on 3 slides, 840 words, about 6 min aloud (slide 3: 700).");
  // A save of other words says nothing of the notes; one of the notes says them anew.
  const path = slidePath(file, 2);
  const text = readFileSync(path, "utf8");
  writeFileSync(path, text.replace("One ferry a day", "One ferry each day"));
  expect((await ao("save", file)).text).not.toContain("aloud");
  const long = slidePath(file, 3);
  writeFileSync(long, readFileSync(long, "utf8").replace(words(700), words(100)));
  expect((await ao("save", file)).text).toContain("The deck now has notes on 3 slides, 240 words, about 2 min aloud.");
});

it("names no slide where the notes are even or short, and a deck with none has no length", async () => {
  const { file } = await newDeck(slide("The ferry", words(20)), slide("The pier", words(110)), slide("The dunes", null));
  expect(second(file)).toBe("4 slides · notes on 2 slides, 130 words, under 1 min aloud");
  const bare = await newDeck(slide("The ferry", null));
  expect(second(bare.file)).toBe("2 slides · notes on 0 slides");
  expect(bare.saved).not.toContain("aloud");
});

it("counts Chinese and Japanese notes by their signs", async () => {
  const { file } = await newDeck(slide("渡船", "潮".repeat(720)));
  expect(second(file)).toBe("2 slides · notes on 1 slide, 720 characters, about 3 min aloud");
  const kana = await newDeck(slide("わたし船", "しお".repeat(300)));
  expect(second(kana.file)).toBe("2 slides · notes on 1 slide, 600 characters, about 2 min aloud");
});
