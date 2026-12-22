// deck.md's `look:` line of a deck ao new made: its colours by a word or in hex digits, the title slide's picture and
// the fonts, written where it changes and read back as the file draws it. A new deck lists a look a subject, and its
// first save says once that it still looks like every other. A second colour that cannot be read where the title slide
// has words in it is named with one that can; the main colours leave none hard to read.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { ao } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";
import { layoutNamed, newDeck, partOf } from "./testing/new-deck.ts";
import { smallDeck, titleOf } from "./testing/small-deck.ts";

afterEach(removeCopies);

const SLIDE = '# slide · layout "Title and Content"\ntitle: Seed list\ncontent:\n  • Beans under the south wall\n';
const deckMd = (file: string): string => readFileSync(join(`${file}.ao`, "deck.md"), "utf8");
const lookOf = (file: string): string | undefined => /^look: (.*)$/mu.exec(deckMd(file))?.[1];
/** The look line written so and saved. */
async function looked(file: string, value: string): Promise<{ readonly exit: number; readonly text: string }> {
  const path = join(`${file}.ao`, "deck.md");
  writeFileSync(path, deckMd(file).replace(/^look: .*$/mu, `look: ${value}`));
  return ao("save", file);
}
const slot = (file: string, name: string): string | undefined =>
  new RegExp(`<a:${name}><a:srgbClr val="(\\w+)"`, "u").exec(partOf(file, "/ppt/theme/theme1.xml"))?.[1];
const pictures = (file: string, layout: string): Set<string> =>
  new Set([...layoutNamed(file, layout).matchAll(/ name="Cover (\w+) \d+"/gu)].map((m) => m[1] ?? ""));

describe("the look of a new deck", () => {
  it("is drawn as its line says: colours, picture and fonts", async () => {
    const { file } = await newDeck(SLIDE);
    const { exit } = await looked(file, "green and gold · leaves · Arial and Calibri");
    const theme = partOf(file, "/ppt/theme/theme1.xml");
    expect({
      exit,
      line: lookOf(file),
      main: slot(file, "accent1"),
      second: slot(file, "accent2"),
      fonts: [...theme.matchAll(/<a:m\w+Font><a:latin typeface="([^"]*)"/gu)].map((m) => m[1]),
      title: pictures(file, "Title Slide"),
      section: pictures(file, "Section Header"),
    }).toEqual({
      exit: 0,
      line: "green and gold · leaves · Arial and Calibri",
      main: "2F6B45",
      second: "E9B13B",
      fonts: ["Arial", "Calibri"],
      title: new Set(["leaves"]),
      section: new Set(["leaves"]),
    });
  });

  it.each([
    ["dark green, cream", "green and sand · tiles · Cambria and Calibri"],
    ["Hills; Arial", "navy and orange · hills · Arial"],
    ["gold and burgundy", "red and gold · tiles · Cambria and Calibri"],
    ["turquoise", "teal and coral · tiles · Cambria and Calibri"],
    ["#7A3B10 & #F2C14E, dots", "7A3B10 and F2C14E · dots · Cambria and Calibri"],
  ])("takes %s as it is meant", async (typed, line) => {
    const { file } = await newDeck(SLIDE);
    const { exit } = await looked(file, typed);
    expect([exit, lookOf(file)]).toEqual([0, line]);
  });

  it("is refused for a word that names nothing, with the line to write", async () => {
    const { file } = await newDeck(SLIDE);
    const { exit, text } = await looked(file, "teal and coral · waves · Calibri");
    expect([exit, text.includes('"waves" is no'), text.includes("write `look: teal and coral · tiles · Calibri`")]).toEqual([1, true, true]);
    expect(lookOf(file)).toBe("navy and orange · tiles · Cambria and Calibri");
  });

  it("takes theme.md's colours changed in the same save over its own", async () => {
    const { file } = await newDeck(SLIDE);
    const theme = join(`${file}.ao`, "theme.md");
    const typed = readFileSync(theme, "utf8").replace(/accent1 \w+/u, "accent1 3A6A4B").replace(/accent4 \w+/u, "accent4 A33B20");
    writeFileSync(theme, typed);
    const { exit } = await looked(file, "green and gold · leaves");
    expect([exit, lookOf(file)]).toEqual([0, "3A6A4B and gold · leaves · Cambria and Calibri"]);
    expect(["accent1", "accent2", "accent4"].map((s) => slot(file, s))).toEqual(["3A6A4B", "E9B13B", "A33B20"]);
  });

  it("names a second colour the title slide's small words cannot be read in, with one that can", async () => {
    const { file } = await newDeck(SLIDE);
    const { text } = await looked(file, "navy and 8A1538");
    const better = /write `look: ([^`]*)`/u.exec(text)?.[1] ?? "";
    expect(better).toMatch(/^navy and [0-9A-F]{6} · tiles/u);
    const again = await looked(file, better);
    expect([again.exit, again.text.includes("hard to see"), lookOf(file)]).toEqual([0, false, better]);
  });
});

it.each(["teal", "green", "olive", "6B8E23", "C71585", "7FB2E5"])("in %s leaves no words on white hard to read", async (main) => {
  const { file } = await newDeck(SLIDE);
  const { exit, text } = await looked(file, main);
  expect([exit, /hard to read|hardly read/u.test(text)]).toEqual([0, false]);
});

describe("a new deck's first save", () => {
  const SAME = /^deck\.md line (\d+): this deck has the colours, the title slide and the fonts every new deck starts with/mu;

  it("says once that its look is the first one, with a look a subject, each a line that writes", async () => {
    const { file, saved } = await newDeck(SLIDE);
    const line = Number(SAME.exec(saved)?.[1]);
    expect(deckMd(file).split("\n")[line - 1]).toMatch(/^look: /u);
    const looks = [...saved.matchAll(/^- [^:]+: (\w+ and \w+ · \w+ · .+)$/gmu)].map((m) => m[1] ?? "");
    expect(looks.length).toBeGreaterThan(7);
    for (const look of looks) {
      const { exit, text } = await looked(file, look);
      expect([look, exit, lookOf(file), SAME.test(text), text.includes("hard to see")]).toEqual([look, 0, look, false, false]);
    }
  });

  it("says nothing of a look already chosen", async () => {
    const { file } = await newDeck();
    await looked(file, "plum and coral · peaks");
    writeFileSync(join(`${file}.ao`, "slides/01a.md"), SLIDE);
    expect(SAME.test((await ao("save", file)).text)).toBe(false);
  });
});

it("no look line stands in a deck that did not start so, and one typed there is refused", async () => {
  const file = written("Seed list.pptx", smallDeck("Seed list", [{ layout: "Title Only", pieces: [titleOf("Seed list")] }]));
  await ao("open", file);
  expect(lookOf(file)).toBeUndefined();
  const path = join(`${file}.ao`, "deck.md");
  writeFileSync(path, deckMd(file).replace(/^language: .*$/mu, (l) => `${l}\nlook: teal and coral`));
  const { exit, text } = await ao("save", file);
  expect([exit, text.includes("theme.md")]).toEqual([1, true]);
});
