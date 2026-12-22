// A [words]{look} whose words are several paragraphs gives each of them the look, in a cell and over several lines; a
// look in { } that no [words] stand before is refused, so neither sign is ever printed on the page.
import { readFileSync, writeFileSync } from "node:fs";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies } from "./testing/files.ts";
import { para } from "./testing/lists.ts";
import { mainXml, wordFile, wordFileWithNotes } from "./testing/word.ts";

afterEach(removeCopies);

const GREY = "{colour 808080}";
const run = (words: string, rPr = ""): string =>
  `<w:r>${rPr}<w:t xml:space="preserve">${words}</w:t></w:r>`;
const PROMPT = run("Type your answer here.", '<w:rPr><w:color w:val="808080"/></w:rPr>');
const cell = (runs: string): string =>
  `<w:tc><w:tcPr><w:tcW w:w="4500" w:type="dxa"/></w:tcPr><w:p>${runs}</w:p></w:tc>`;
const row = (a: string, b: string): string => `<w:tr>${cell(a)}${cell(b)}</w:tr>`;
const TABLE = `<w:tbl><w:tblPr><w:tblW w:w="9000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="4500"/><w:gridCol w:w="4500"/></w:tblGrid>${row(run("what the work is for"), PROMPT)}${row(run("what the work will cost"), run("not known yet, to be set in the spring"))}</w:tbl>`;

const form = (): string =>
  wordFile("the form.docx", `${para("1 of 2")}${TABLE}<w:p>${run("In short, in words anyone reads: ")}${PROMPT}</w:p>`);

/** Each paragraph of the saved body as its runs' words, a grey run's in < >, and "- " before a list item's. */
function paragraphs(file: string): string[] {
  return [...mainXml(file).matchAll(/<w:p[ >].*?<\/w:p>/gsu)].map(([p]) => {
    const runs = [...p.matchAll(/<w:r[ >].*?<\/w:r>/gsu)].map(([r]) => {
      const words = [...r.matchAll(/<w:t(?: [^>]*)?>([^<]*)</gu)].map((m) => m[1]).join("");
      const bold = r.includes("<w:b/>") ? `*${words}*` : words;
      return r.includes('<w:color w:val="808080"/>') ? `<${bold}>` : bold;
    });
    return `${p.includes("<w:numPr>") ? "- " : ""}${runs.join("")}`;
  });
}

async function saved(
  file: string,
  edit: (body: string) => string,
  flags: readonly string[] = [],
): Promise<{ exit: number; text: string }> {
  expect((await runAo(["open", file, ...flags], {})).exit).toBe(0);
  editBody(file, (ls) => edit(ls.join("\n")).split("\n"));
  const { exit, text } = await runAo(["save", file, ...flags], {});
  return { exit, text };
}

const inCell = (words: string) => (body: string): string =>
  body.replace(`| [Type your answer here.]${GREY}`, `| ${words}`);

describe("a look over several paragraphs of a cell", () => {
  it.each([
    ["each paragraph", `[One. ¶ Two. ¶ Three.]${GREY}`, ["<One.>", "<Two.>", "<Three.>"]],
    ["the words it covers", `by [sea ¶ or air]${GREY} only`, ["by <sea>", "<or air> only"]],
    ["the items typed in it", `[- oak ¶ - ash]${GREY}`, ["- <oak>", "- <ash>"]],
    ["words in brackets", `[\\[oak\\] \\[ash\\] ¶ elm]${GREY}`, ["<[oak] [ash]>", "<elm>"]],
    ["words with marks", `[one **two ¶ three** four]${GREY}`, ["<one ><*two*>", "<*three*>< four>"]],
  ])("is on %s", async (_, words, want) => {
    const file = form();
    const { exit, text } = await saved(file, inCell(words));
    expect(paragraphs(file).slice(2, 2 + want.length)).toEqual(want);
    expect(exit, text).toBe(0);
  });

  it("is on each paragraph of a tracked save", async () => {
    const file = form();
    const { exit, text } = await saved(file, inCell(`[One. ¶ Two.]${GREY}`), ["--track"]);
    expect(mainXml(file)).not.toContain("{colour");
    expect(exit, text).toBe(0);
    expect(bodyLines(file).join("\n")).toContain(`[One.]${GREY} ¶ `);
  });
});

it("reads bold over two paragraphs of a cell, and the * that ends two as signs", async () => {
  const file = form();
  const { exit, text } = await saved(file, inCell("**oak ¶ ash** ¶ elm* ¶ fir*"));
  expect(paragraphs(file).slice(2, 6)).toEqual(["*oak*", "*ash*", "elm*", "fir*"]);
  expect(exit, text).toBe(0);
});

describe("a look over several lines", () => {
  it("is on each line's words, their markers outside it", async () => {
    const file = form();
    const { exit, text } = await saved(file, (body) =>
      body.replace("reads: [Type your answer here.]", "reads: [One.\nTwo.\n- Three.]"),
    );
    expect(paragraphs(file).slice(5)).toEqual(["In short, in words anyone reads: <One.>", "<Two.>", "- <Three.>"]);
    expect(exit, text).toBe(0);
  });

  it("is refused over a table's row", async () => {
    const file = form();
    const { exit, text } = await saved(file, (body) =>
      body.replace("1 of 2", "[1 of 2").replace("reads: [", "reads: "),
    );
    expect(exit).toBe(1);
    expect(text).toContain(`${GREY} follows no [words]`);
  });
});

describe("a look in { } that follows no [words]", () => {
  it.each([
    ["with no [ before it", `oak or ash]${GREY}`],
    ["with no ] before it", `[oak or ash${GREY}`],
    ["alone", `oak or ash${GREY}`],
  ])("is refused in a cell, %s", async (_, words) => {
    const file = form();
    const before = mainXml(file);
    const { exit, text } = await saved(file, inCell(words));
    expect(exit).toBe(1);
    expect(text).toContain(`${GREY} follows no [words]: a look goes on words as [words]${GREY}`);
    expect(mainXml(file)).toBe(before);
  });

  it("is refused in a note, whose words take no look", async () => {
    const file = wordFileWithNotes("the times.docx", para("the times"), ["in June only"]);
    expect((await runAo(["open", file], {})).exit).toBe(0);
    const notes = `${file}.ao/notes.md`;
    writeFileSync(notes, readFileSync(notes, "utf8").replace("June", `[June]${GREY}`));
    const { exit, text } = await runAo(["save", file], {});
    expect(exit).toBe(1);
    expect(text).toContain("A note's words take no font, size or colour of their own");
  });

  it("is the document's own text where it holds it, shown escaped, and stays so in a line edited", async () => {
    const file = wordFile("the words.docx", para(`so [the word]${GREY} so, or {10 pt} alone.`));
    const { exit, text } = await saved(file, (body) => {
      expect(body).toContain("so [the word]\\{colour 808080} so, or \\{10 pt} alone.");
      return body.replace("alone.", "by itself.");
    });
    expect(paragraphs(file)[0]).toBe(`so [the word]${GREY} so, or {10 pt} by itself.`);
    expect(exit, text).toBe(0);
  });
});
