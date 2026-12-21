// A new slide's footer line is answered by the footer the slide gets, the nearest slide's of its layout as the save
// leaves it, which may be other words than deck.md's: a line of those words is the slide's own, one of deck.md's words
// is written on the new slide alone, and one of neither is named as not written, with both.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { ao, edit, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const [DECK, OWN, OTHER] = ["Rook tally · dusk", "Rook tally · dawn", "Rook tally · noon"];

const newSlide = (file: string, name: string, title: string, foot: string | null): void =>
  writeFileSync(
    join(`${file}.ao`, "slides", `${name}.md`),
    `# slide · layout "Title Only"\ntitle: ${title}\n${foot === null ? "" : `footer: ${foot}\n`}`,
  );
const setDeck = (file: string, footer: string): void => {
  const md = join(`${file}.ao`, "deck.md");
  writeFileSync(md, readFileSync(md, "utf8").replace(/^footer: .*$/mu, `footer: ${footer}`));
};
const ownFooter = (file: string, n: number, words: string): void =>
  edit(file, n, /^\{[a-z0-9]+\} footer · /u, (l) => l.replace(/: [^:]*$/u, `: ${words}`));

/** A starter's deck whose slides 2 to 4 show deck.md's footer, but slide 2, whose own footer holds other words. */
async function deck(): Promise<string> {
  const file = written("Rooks.pptx", new Uint8Array());
  rmSync(file);
  await ao("new", file);
  setDeck(file, DECK);
  for (const [i, title] of ["Nests", "Twigs", "Fledglings"].entries()) newSlide(file, `0${i + 2}-x`, title, null);
  expect((await ao("save", file)).exit).toBe(0);
  ownFooter(file, 2, OWN);
  expect((await ao("save", file)).exit).toBe(0);
  return file;
}

const footerOn = (file: string, n: number): string | undefined =>
  /^\{[a-z0-9]+\} footer · .*: ([^:]*)$/mu.exec(readFileSync(slidePath(file, n), "utf8"))?.[1];
/** What a save says of its new slides' footers, and which lines it does not write. */
const saidOf = (text: string): string[] =>
  text.split("\n").flatMap((l) => [
    ...(/; (its footer .*)$/u.exec(l)?.slice(1) ?? []),
    ...(/: not written: (.*)$/u.exec(l)?.slice(1) ?? []),
  ]);

const COMES = "its footer comes with the layout, its line now the slide's own";

it.each([
  ["the words of the slide before it", OWN, 0, OWN, COMES],
  ["deck.md's words", DECK, 0, DECK, `its footer "${DECK}"`],
  [
    "words of neither",
    OTHER,
    1,
    OWN,
    `a new slide's footer is the nearest slide's, here "${OWN}", or the words of deck.md's \`footer:\` line, "${DECK}": write one of these on this line, or leave it out; once the slide is saved, its own footer line takes other words`,
  ],
])("answers a footer line of %s after a slide with a footer of its own", async (_, line, exit, shows, said) => {
  const file = await deck();
  newSlide(file, "02a", "Perches", line);
  const saved = await ao("save", file);
  expect({ exit: saved.exit, said: saidOf(saved.text), shows: [2, 3, 4].map((n) => footerOn(file, n)) }).toEqual({
    exit,
    said: [said],
    shows: [OWN, shows, DECK],
  });
});

it("judges the line by the footer the same save leaves on the nearest slide", async () => {
  const file = await deck();
  setDeck(file, OTHER);
  newSlide(file, "02a", "Perches", OWN);
  const saved = await ao("save", file);
  expect({ exit: saved.exit, said: saidOf(saved.text), shows: [2, 3, 4].map((n) => footerOn(file, n)) }).toEqual({
    exit: 1,
    said: [`the footer's words are deck.md's \`footer:\` line, now "${OTHER}": change them there, and delete this line`],
    shows: [OTHER, OTHER, OTHER],
  });
});

it("writes each new slide's footer line after another new one's, and beside a slide the save deletes", async () => {
  const file = await deck();
  newSlide(file, "02a", "Perches", DECK);
  newSlide(file, "02b", "Broods", null);
  rmSync(slidePath(file, 2));
  const saved = await ao("save", file);
  expect({ exit: saved.exit, said: saidOf(saved.text), shows: [2, 3, 4].map((n) => footerOn(file, n)) }).toEqual({
    exit: 0,
    said: [`its footer "${DECK}"`],
    shows: [DECK, DECK, DECK],
  });
});
