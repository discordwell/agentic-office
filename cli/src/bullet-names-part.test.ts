// A new bullet that speaks of a numbered part, "- Section 4 covers the gate", or of a quarter, "- Q3 was wet", keeps
// its bullet and its words: where the text goes on in small letters, beside the document's bullets, and where a list
// would start at another number than 1. Steps typed in order from 1 still make a list, and a later line goes on from
// them; so does a line typed among the document's own numbered items, whatever its words.
import { rmSync } from "node:fs";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, inserted, removeCopies, written } from "./testing/files.ts";
import { item, otherTool, para } from "./testing/lists.ts";

afterEach(removeCopies);

const level = (fmt: string, text: string): string =>
  `<w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="${fmt}"/><w:lvlText w:val="${text}"/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="720" w:hanging="720"/></w:pPr></w:lvl>`;
const list = (id: number, fmt: string, text: string): string =>
  `<w:abstractNum w:abstractNumId="${id}"><w:multiLevelType w:val="singleLevel"/>${level(fmt, text)}</w:abstractNum>`;
const num = (id: number): string => `<w:num w:numId="${id}"><w:abstractNumId w:val="${id}"/></w:num>`;

/** A file with two bulleted items and two numbered "Section 1", "Section 2", a paragraph after each pair. */
const orchard = (): string =>
  otherTool(
    "orchard.docx",
    [
      item("Grafting is in part two.", 30),
      item("Picking is in part three.", 30),
      para("The rules follow."),
      item("the gate is shut at dusk.", 31),
      item("the keys hang in the shed.", 31),
      para("Closing."),
    ].join(""),
    list(30, "bullet", "•") + list(31, "decimal", "Section %1"),
    num(30) + num(31),
  );

/** A file of two headings numbered "Section 1" and "Section 2", each over a paragraph. */
const chapters = (): string => {
  const heading = (words: string): string =>
    para(words, '<w:pStyle w:val="Heading1"/><w:numPr><w:ilvl w:val="0"/><w:numId w:val="31"/></w:numPr>');
  const body = [heading("Trees"), para("The trees are old."), heading("Bees"), para("The bees are fed.")];
  return otherTool("chapters.docx", body.join(""), list(31, "decimal", "Section %1"), num(31));
};

/** A new file whose body holds `lines`. */
async function sheet(lines: readonly string[]): Promise<{ file: string; save: { exit: number; text: string } }> {
  const file = written("sheet.docx", new Uint8Array());
  rmSync(file);
  await runAo(["new", file], {});
  editBody(file, (ls) => [...lines, ...ls.filter((l) => l.includes("⟦end of the document⟧"))]);
  return { file, save: await runAo(["save", file], {}) };
}

/** The folder's lines without their anchors, those that hold words of `about`. */
const shown = (file: string, about: RegExp): string[] =>
  bodyLines(file)
    .filter((l) => about.test(l))
    .map((l) => l.replace(/^\{\w+\} /u, ""));

describe("a new bullet that speaks of a numbered part", () => {
  it.each([
    ["in a sentence", ["Section 4 covers the gate and its keys.", "Section 7 covers the beehives.", "On 4 May the nets go up."]],
    ["whose numbers go on", ["Section 3 covers the gate and its keys.", "Section 4 covers the beehives."]],
    ["by its title", ["Section 1 Gate and keys", "Section 2 Beehives"]],
  ])("is a bullet beside the document's bullets, %s", async (_, words) => {
    const file = orchard();
    await runAo(["open", file], {});
    editBody(file, inserted("Picking is", ...words.map((w) => `- ${w}`)));
    const saved = await runAo(["save", file], {});
    expect(saved.exit, saved.text).toBe(0);
    expect(shown(file, /Gate|gate and|eehives|nets/u)).toEqual(words.map((w) => `- ⟨•⟩ ${w}`));
  });

  it.each([
    ["in small letters after it", ["Section 1 covers the gate.", "Section 2 covers the beehives."]],
    ["of quarters in small letters", ["Q1 was wet.", "Q2 was dry."]],
    ["whose first number is not 1", ["Q3 Rain on most days", "Q4 Sleet"]],
    ["whose numbers pass one over", ["Section 1 Gate", "Section 3 Beehives"]],
    ["with a bullet of no number between", ["Part 1 Gate", "The shed has no part.", "Part 2 Beehives"]],
  ])("is a bullet in a new list, %s", async (_, words) => {
    const { file, save } = await sheet(["The sheet", ...words.map((w) => `- ${w}`)]);
    expect(save.exit, save.text).toBe(0);
    expect(shown(file, /⟨/u)).toEqual(words.map((w) => `- ⟨•⟩ ${w}`));
  });

  it.each([
    ["a bullet", "- ", ["Section 3 Gate and keys"], "- ⟨•⟩ "],
    ["a plain sentence", "", ["Section 2.1 covers the gate.", "Section 2.2 covers the beehives."], ""],
  ])("is %s under a heading whose number it goes on from", async (_, typed, words, laid) => {
    const file = chapters();
    await runAo(["open", file], {});
    editBody(file, inserted("The bees are fed.", ...words.map((w) => `${typed}${w}`)));
    const saved = await runAo(["save", file], {});
    expect(saved.exit, saved.text).toBe(0);
    expect(shown(file, /Gate|gate|beehives/u)).toEqual(words.map((w) => `${laid}${w}`));
  });
});

describe("a line numbered with a word", () => {
  it("is a list's from 1, and goes on from that list after a paragraph", async () => {
    const { file, save } = await sheet([
      "The sheet",
      "- Step 1 Close the valve.",
      "- Step 2 Drain the tank.",
      "Wait an hour.",
      "- Step 3 Wipe the tank.",
      "- Step 4 Open the valve.",
    ]);
    expect(save.exit, save.text).toBe(0);
    expect(shown(file, /⟨/u)).toEqual([
      "- ⟨Step 1⟩ Close the valve.",
      "- ⟨Step 2⟩ Drain the tank.",
      "- ⟨Step 3⟩ Wipe the tank.",
      "- ⟨Step 4⟩ Open the valve.",
    ]);
  });

  it("joins the document's own items of that form, in small letters as they are", async () => {
    const file = orchard();
    await runAo(["open", file], {});
    editBody(file, inserted("the keys hang", "- Section 3 the shed is locked."));
    const saved = await runAo(["save", file], {});
    expect(saved.exit, saved.text).toBe(0);
    expect(shown(file, /shed is/u)).toEqual(["- ⟨Section 3⟩ the shed is locked."]);
  });
});
