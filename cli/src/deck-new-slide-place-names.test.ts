// A new slide's line at the left edge that names a place its layout has not. A common name for a slide's words, `text:`
// or `body:`, is the layout's one open place for them, and so are lines with no name under the title's words; the
// receipt says where they went. Where no one place is open, and for any other name, the line is refused by the places
// the layout has. None of them ends as a second line of the title.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

/** A new slide of the layout theme.md lists with these places, saved in a new deck: each place's words, and the receipt. */
async function slideOf(
  places: string,
  ...lines: string[]
): Promise<{ readonly shown: string[]; readonly text: string; readonly exit: number }> {
  const file = written("Ferry times.pptx", new Uint8Array());
  rmSync(file);
  await ao("new", file);
  const theme = readFileSync(join(`${file}.ao`, "theme.md"), "utf8");
  const layout = new RegExp(`^- "([^"]+)": ${places} · `, "mu").exec(theme)?.[1] ?? "";
  writeFileSync(join(`${file}.ao`, "slides/01a.md"), [`# slide · layout "${layout}"`, ...lines, ""].join("\n"));
  const saved = await ao("save", file);
  const shown = readFileSync(slidePath(file, 2), "utf8").split("\n").flatMap((l) => {
    const name = /^\{[a-z0-9]+\} (\w+) · /u.exec(l)?.[1];
    if (name !== undefined) return name === "slide" ? [] : [`${name}:`];
    const words = /^ +\{[a-z0-9]+\} (.*)$/u.exec(l)?.[1];
    return words !== undefined ? [words] : /^[A-Za-z]\w*: ./u.test(l) ? [`as typed: ${l}`] : [];
  });
  return { shown, ...saved };
}

const readAs = (text: string): string[] =>
  text.split("\n").flatMap((l) => /^- slides\/01a\.md (line \d+: .* (?:is|are) read as `\w+:`)/u.exec(l)?.[1] ?? []);
const refused = (text: string): string[] =>
  text.split("\n").flatMap((l) => /^- slides\/01a\.md line \d+: not written: (.*?and the new pieces)/u.exec(l)?.[1] ?? []);

it("puts a line named text: or body: in the layout's one open place for words, and says so", async () => {
  const one = await slideOf("title, content", "title: Ferry times", "text: Three crossings a day");
  expect({ exit: one.exit, shown: one.shown, readAs: readAs(one.text) }).toEqual({
    exit: 0,
    shown: ["title:", "Ferry times", "content:", "• Three crossings a day"],
    readAs: ["line 3: `text:` is read as `content:`"],
  });
  const list = await slideOf("title, content", "Title: Ferry times", "body · text 20 pt:", "- Bikes go free", "- Dogs on a lead");
  expect({ exit: list.exit, shown: list.shown, readAs: readAs(list.text) }).toEqual({
    exit: 0,
    shown: ["title:", "Ferry times", "content:", "• Bikes go free", "• Dogs on a lead"],
    readAs: ["line 3: `body:` is read as `content:`"],
  });
});

it("puts a list with no name at the left edge under the title's words in that place, and says so", async () => {
  const { shown, text, exit } = await slideOf("title, content", "title: Ferry times", "- Bikes go free", "- Dogs on a lead", "notes:", "text: Smile");
  expect({ exit, shown, readAs: readAs(text) }).toEqual({
    exit: 0,
    shown: ["title:", "Ferry times", "content:", "• Bikes go free", "• Dogs on a lead", "text: Smile"],
    readAs: ["line 3: the lines typed at the left edge under the title are read as `content:`"],
  });
});

it("refuses a name no place of the layout answers to, with the places it has, and keeps the line as typed", async () => {
  const two = await slideOf("title, left, right", "title: Ferry times", "text: Three crossings a day");
  expect({ exit: two.exit, shown: two.shown, refused: refused(two.text) }).toEqual({
    exit: 1,
    shown: ["title:", "Ferry times", "left:", "right:", "as typed: text: Three crossings a day"],
    refused: [expect.stringMatching(/^the layout ".*" has no "text" placeholder: a slide of it holds its title, left, right and/u)],
  });
  const other = await slideOf("title, content", "title: Ferry times", "caption: Last boat at dusk", "content: Bikes go free");
  expect({ exit: other.exit, shown: other.shown, refused: refused(other.text) }).toEqual({
    exit: 1,
    shown: ["title:", "Ferry times", "content:", "• Bikes go free", "as typed: caption: Last boat at dusk"],
    refused: [expect.stringMatching(/^the layout ".*" has no "caption" placeholder: a slide of it holds its title, content and/u)],
  });
});

it("keeps lines with a colon in a list at the left edge as its words", async () => {
  const { shown, exit } = await slideOf("title, content", "title: Ferry times", "content:", "Monday: three", "winter: none");
  expect({ exit, shown }).toEqual({ exit: 0, shown: ["title:", "Ferry times", "content:", "• Monday: three", "• winter: none"] });
});
