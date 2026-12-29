// The folder's own marks where they would stand in the document as words: `****` left where bold words were taken out marks
// nothing, a line's `[Title]` behind the `**` of its first words is the line's, and one behind a line break is told of. A
// hotel's four stars, a card's hidden figures and brackets that are the document's own stay words.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, removeCopies } from "./testing/files.ts";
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

it("four stars that mark no words go, and those that are words, by a sign before them, a card's number or the document's own way, stay", async () => {
  for (const [line, words] of [["Yours, Ines Ode****", "Yours, Ines Ode"], ["Yours, **** Ode", "Yours, Ode"], ["**Yours**, Ode ****", "Yours, Ode"]] as const) {
    const out = await signed(line);
    expect([line, out.words, out.text.includes("marks no words and is left out")]).toEqual([line, words, true]);
  }
  for (const [line, words] of [["Yours, Ode \\*\\*\\*\\*", "Yours, Ode ****"], ["From card **** **** **** 1234", "From card **** **** **** 1234"], ["We stay at the Hotel Alba ****", "We stay at the Hotel Alba ****"]] as const) {
    const out = await signed(line);
    expect([line, out.words, out.text.includes("left out")]).toEqual([line, words, false]);
  }
  expect((await signed("Yours, Ode****", "Song of the year: Tide ****")).words).toBe("Yours, Ode****");
});

it("a line's style or look typed behind its first ** is the line's, and words where it names none, more follow or a line break is before it", async () => {
  for (const [line, xml] of [["**[Title] Lantern Choir**", '<w:pStyle w:val="Title"/>'], ["**[Title]** Lantern Choir", '<w:pStyle w:val="Title"/>'], ["**[centered] Lantern** Choir", '<w:jc w:val="center"/>'], ["[centered] **[Title] Lantern Choir**", '<w:pStyle w:val="Title"/>']] as const) {
    const out = await signed(line);
    expect([line, out.words, out.last.includes(xml), /on line \d+ read as `\[/u.test(out.text)]).toEqual([line, "Lantern Choir", true, true]);
  }
  for (const line of ["**[Title] [Surname]**", "**[Your name] here**", "**\\[Title] of the song**"]) {
    const out = await signed(line);
    expect([out.words, out.text.includes("read as")]).toEqual([line.replaceAll(/[*\\]/gu, ""), false]);
  }
  const broken = await signed("Yours, Ode↵[Title] Lantern Choir");
  expect([broken.words, /`\[Title\]` on line \d+ stands in the document as words/u.test(broken.text)]).toEqual(["Yours, Ode/[Title] Lantern Choir", true]);
});
