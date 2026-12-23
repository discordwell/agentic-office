// The folder's own marks where they would stand in the document as words: `****` left where bold words were taken out marks
// nothing, a line's `[Title]` behind the `**` of its first words is the line's, and one behind a line break is told of. A
// hotel's four stars, a card's hidden figures and brackets that are the document's own stay words.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { slidePath } from "./testing/deck-folder.ts";
import { editBody, removeCopies, written } from "./testing/files.ts";
import { deckPart } from "./testing/small-deck.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const para = (text: string, bold = false): string => `<w:p><w:r>${bold ? "<w:rPr><w:b/></w:rPr>" : ""}<w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;

/** What a save makes of a letter with `line` for the words of its last. */
async function signed(line: string, first = "Dear all,") {
  const file = wordFile("Letter.docx", para("Lantern Choir", true) + para(first) + para("Yours, Ines"));
  expect((await runAo(["open", file], {})).exit).toBe(0);
  editBody(file, (ls) => ls.map((l) => l.replace("Yours, Ines", line)));
  const { text } = await runAo(["save", file], {});
  const last = mainXml(file).split("<w:p>").at(-1)?.split("</w:p>")[0] ?? "";
  return { text, last, words: last.replaceAll("<w:br/>", "/").replaceAll(/<[^>]+>/gu, "") };
}

describe("four stars", () => {
  it.each([
    ["Yours, Ines Ode****", "Yours, Ines Ode"],
    ["Yours, **** Ode", "Yours, Ode"],
    ["**Yours**, Ode ****", "Yours, Ode"],
  ])("that mark no words go, %s", async (line, words) => {
    const out = await signed(line);
    expect(out.words, out.text).toBe(words);
    expect(out.text).toContain("marks no words and is left out; for the stars themselves, type `\\*\\*\\*\\*`");
  });

  it.each([
    ["Yours, Ode \\*\\*\\*\\*", "Yours, Ode ****"],
    ["From card **** **** **** 1234", "From card **** **** **** 1234"],
    ["We stay at the Hotel Alba ****", "We stay at the Hotel Alba ****"],
  ])("that are words stay, %s", async (line, words) => {
    const out = await signed(line);
    expect(out.words, out.text).toBe(words);
    expect(out.text).not.toContain("left out");
  });

  it("stay where the document has its own", async () => {
    expect((await signed("Yours, Ode****", "Song of the year: Tide ****")).words).toBe("Yours, Ode****");
  });

  it("go from a slide too", async () => {
    const file = written("Choir.pptx", new Uint8Array());
    rmSync(file);
    await runAo(["new", file], {});
    writeFileSync(join(`${file}.ao`, "slides/02.md"), '# slide · layout "Title Only"\ntitle: Songs of the sea****\n');
    const { exit, text } = await runAo(["save", file], {});
    expect(exit, text).toBe(0);
    expect(text).toContain("`****` on line 2 marks no words and is left out");
    expect(deckPart(file, "/ppt/slides/slide2.xml")).toContain("Songs of the sea</a:t>");
    expect(readFileSync(slidePath(file, 2), "utf8")).not.toContain("****");
  });
});

describe("a line's style or look typed behind its first **", () => {
  it.each([
    ["**[Title] Lantern Choir**", "Lantern Choir", '<w:pStyle w:val="Title"/>'],
    ["**[Title]** Lantern Choir", "Lantern Choir", '<w:pStyle w:val="Title"/>'],
    ["**[centered] Lantern** Choir", "Lantern Choir", '<w:jc w:val="center"/>'],
    ["[centered] **[Title] Lantern Choir**", "Lantern Choir", '<w:pStyle w:val="Title"/>'],
  ])("is the line's, %s", async (line, words, xml) => {
    const out = await signed(line);
    expect(out.words, out.text).toBe(words);
    expect(out.last).toContain(xml);
    expect(out.text).toMatch(/`\*\*\[(?:Title|centered)\]` on line \d+ read as `\[(?:Title|centered)\]` before the words/u);
  });

  it.each(["**[Title] [Surname]**", "**[Your name] here**", "**\\[Title] of the song**"])("is words where it names none or more follow, %s", async (line) => {
    const out = await signed(line);
    expect(out.words, out.text).toBe(line.replaceAll(/[*\\]/gu, ""));
    expect(out.text).not.toContain("read as");
  });

  it("is told of as words behind a line break", async () => {
    const out = await signed("Yours, Ode↵[Title] Lantern Choir");
    expect(out.words, out.text).toBe("Yours, Ode/[Title] Lantern Choir");
    expect(out.text).toMatch(/`\[Title\]` on line \d+ stands in the document as words, since it is behind a line break/u);
    expect((await signed("Yours, Ode↵[Alto] Lantern Choir")).text).not.toContain("as words");
  });
});
