// The notes' line by the names people give it, on a new slide and on one that stands: what follows is in the slide's
// notes and none of it on the slide, where a capital put the speaker's words on it. A second notes line under notes that
// stand adds to them. Words that only start with the word, and a line of a list under its own box, stay words.
import { readdirSync, readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { removeCopies } from "./testing/files.ts";
import { newDeck, partOf, slideXml } from "./testing/new-deck.ts";

afterEach(removeCopies);

const SLIDE = '# slide · layout "Title Only"\ntitle: Boats\ntext box · x 1.00 y 2.00 w 6.00 h 1.20:\n  Ropes';
const wordsOf = (xml: string): string[] => [...xml.matchAll(/<a:t>([^<]*)</gu)].map((m) => m[1] ?? "");
/** The words of the notes of the deck's one slide with any, its number left out. */
function notesOf(file: string): string[] {
  const words = [1, 2, 3].flatMap((n) => {
    try {
      return wordsOf(partOf(file, `/ppt/notesSlides/notesSlide${n}.xml`));
    } catch {
      return [];
    }
  });
  return words.filter((w) => !/^\d*$/u.test(w));
}

const LINES: readonly (readonly [string, string])[] = [
  ["Notes:\n  Greet the crew", "Notes:"],
  ["Notes: Greet the crew", "Notes:"],
  ["notes :\n  Greet the crew", "notes :"],
  ["Speaker notes:\n  Greet the crew", "Speaker notes:"],
  ["speaker notes: Greet the crew", "speaker notes:"],
  ["Speaker's Notes: Greet the crew", "Speaker's Notes:"],
  ["**Notes:** Greet the crew", "Notes:"],
  ["**Presenter notes**: Greet the crew", "Presenter notes:"],
  ["## Notes\n  Greet the crew", "Notes"],
  ["Speaker notes\n  Greet the crew", "Speaker notes"],
];

describe("the notes' line by another name", () => {
  it.each(LINES)("starts the notes: %s", async (line, said) => {
    const { file, saved } = await newDeck(`${SLIDE}\n${line}`);
    expect(saved).toContain(`"${said}" is read as the slide's notes`);
    expect(wordsOf(slideXml(file, 2)).join(" ")).not.toMatch(/notes|Greet/iu);
    expect(notesOf(file)).toEqual(["Greet the crew"]);
    const path = slidePath(file, 2);
    writeFileSync(path, `${readFileSync(path, "utf8").trimEnd()}\n${line.replace("Greet", "Thank")}\n`);
    const s = await ao("save", file);
    expect(s.exit, s.text).toBe(0);
    expect(s.text).not.toContain("deleted");
    expect(notesOf(file)).toEqual(["Greet the crew", "Thank the crew"]);
  });

  it("is told from words that start with it", async () => {
    const { file } = await newDeck(`${SLIDE}\n  Notes: kept in the log\nnotes:\n  Notes on the harvest: read them out`);
    expect(wordsOf(slideXml(file, 2))).toContain("Notes: kept in the log");
    expect(notesOf(file)).toEqual(["Notes on the harvest: read them out"]);
  });
});

it("a second notes line adds to the notes that stand, and a box typed between is a box", async () => {
  const { file } = await newDeck(`${SLIDE}\nnotes:\n  Greet the crew\n  Name the boats`);
  const path = slidePath(file, 2);
  writeFileSync(path, `${readFileSync(path, "utf8").trimEnd()}\ntext box · x 1.00 y 4.00 w 6.00 h 0.60: Sails\nnotes:\n  Thank the crew\n`);
  const s = await ao("save", file);
  expect(s.exit, s.text).toBe(0);
  expect(s.text).not.toContain("deleted");
  expect(notesOf(file)).toEqual(["Greet the crew", "Name the boats", "Thank the crew"]);
  expect(wordsOf(slideXml(file, 2))).toContain("Sails");
  expect(readdirSync(join(`${file}.ao`, "slides"))).toHaveLength(2);
});
