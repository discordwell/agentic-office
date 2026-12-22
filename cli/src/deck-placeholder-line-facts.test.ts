// A placeholder's line with no anchor on a slide that stands, one made again after its line was deleted or an empty one
// filled by its name, takes what the line gives it beside its words, as a new slide's does: its size, its words' setting,
// its colours and its own box. A fact no save writes there is named, and the words are written all the same.
import { afterEach, describe, expect, it } from "vitest";
import { ao, edit, reread } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";
import { deckPart, smallDeck, titleOf } from "./testing/small-deck.ts";

afterEach(removeCopies);

const TITLE = /^\{\w+\} title/u;
const deck = (words: string): Uint8Array =>
  smallDeck("Loom notes", [{ layout: "Title Only", pieces: [titleOf(words)] }, { layout: "Title Only", pieces: [titleOf("Warp")] }]);

/** The title's line made again as `line`, once the save that deleted the old one has. */
async function again(line: string) {
  const file = written("loom notes.pptx", deck("Heddles"));
  expect((await ao("open", file)).exit).toBe(0);
  edit(file, 1, TITLE, () => "");
  expect((await ao("save", file)).exit).toBe(0);
  edit(file, 1, /^# /u, (l) => `${l}\n${line}`);
  return { file, ...(await ao("save", file)) };
}

/** `line` typed under the line of an empty title. */
async function filled(line: string) {
  const file = written("loom notes.pptx", deck(""));
  expect((await ao("open", file)).exit).toBe(0);
  edit(file, 1, TITLE, (l) => `${l}\n${line}`);
  return { file, ...(await ao("save", file)) };
}

const titleLine = async (file: string): Promise<string> =>
  (await reread(file, 1)).split("\n").find((l) => TITLE.test(l)) ?? "";

/** The colours slide 1 states, in the file's order: a piece's fill before its words'. */
const coloursIn = (file: string): string[] =>
  [...new Set([...deckPart(file, "/ppt/slides/slide1.xml").matchAll(/<a:srgbClr val="(\w{6})"/gu)].map((m) => m[1] ?? ""))];

describe.each([["made again", again], ["empty, filled by its name", filled]] as const)("a title %s", (_, typed) => {
  it("takes its line's size, setting, colours and box", async () => {
    const { file, exit, text } = await typed(
      "title · x 1.00 y 0.60 w 8.00 h 0.90 · text 28 pt · centered · words 1F5C8A on EAF0F5: Bobbins",
    );
    expect(exit, text).toBe(0);
    const line = await titleLine(file);
    expect(line).toContain("title · x 1.00 y 0.60 w 8.00 h 0.90");
    expect(line).toContain(" · text 28 pt · centered");
    expect(coloursIn(file)).toEqual(["EAF0F5", "1F5C8A"]);
  });

  it("keeps its words beside a fact it does not take, which is named", async () => {
    const { file, exit, text } = await typed("title · blinking: Bobbins");
    expect(text).toMatch(/"blinking" is no fact a save writes/u);
    expect(exit).toBe(1);
    expect(await reread(file, 1)).toContain("Bobbins");
    expect((await ao("save", file)).text).toMatch(/^Nothing to save/u);
  });
});

it("a slide number made again takes its line's colours", async () => {
  const file = written("loom notes.pptx", deck("Heddles"));
  expect((await ao("open", file)).exit).toBe(0);
  edit(file, 1, TITLE, (l) => `${l}\nslide number · words C0504D on FFFFFF`);
  const { exit, text } = await ao("save", file);
  expect(exit, text).toBe(0);
  expect(coloursIn(file)).toEqual(["C0504D"]);
});
