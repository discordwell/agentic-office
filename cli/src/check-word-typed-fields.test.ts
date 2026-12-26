// ao check on words that a change typed over what a field of a Word file fills in by itself, which Word puts back.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies } from "./testing/files.ts";
import { para } from "./testing/toc.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const run = (inner: string): string => `<w:r>${inner}</w:r>`;
const field = (code: string, words: string, more = ""): string =>
  `<w:p>${run(`<w:fldChar w:fldCharType="begin"${more}/>`)}${run(`<w:instrText xml:space="preserve"> ${code} </w:instrText>`)}${run('<w:fldChar w:fldCharType="separate"/>')}${run(`<w:t>${words}</w:t>`)}${run('<w:fldChar w:fldCharType="end"/>')}</w:p>`;
const file = (title: string, body: string): string => wordFile("Tides.docx", `${body}${para("The boats go out at six.")}`, undefined, title);

async function findings(now: string, old: string): Promise<string[]> {
  const { text } = await runAo(["check", now, "--against", old], { PATH: "" });
  return text.split("\n").filter((l) => l.includes("typed over"));
}

it("names a title typed over a field that shows the file's own", async () => {
  const old = file("Tides in spring", field("TITLE", "Tides in spring"));
  expect(await findings(file("Tides in spring", field("TITLE", "Tides in autumn")), old)).toEqual([
    '- the text: "Tides in autumn" is typed over what a field fills in (TITLE): Word puts the file\'s title back there, "Tides in spring", once it updates its fields. Give the file that title too (python-docx: `doc.core_properties.title = "Tides in autumn"`), or take the field out and leave the words.',
  ]);
});

it("names a day typed over a field that shows the one on which the file is opened", async () => {
  const code = 'DATE \\@ "d MMMM yyyy"';
  // No day that a program could have put there today.
  const day = ((new Date().getUTCDate() + 9) % 27) + 1;
  const old = file("Tides", field(code, "1 March 2019"));
  expect(await findings(file("Tides", field(code, `${day} June 2031`)), old)).toEqual([
    `- the text: "${day} June 2031" is typed over what a field fills in (DATE): Word shows the day on which the file is opened there once it updates its fields, which it does as it opens the file. Take the field out and leave the words, if they are to stay.`,
  ]);
});

it("says nothing where the file's title went along, a program filled the field in, or it is locked", async () => {
  const old = file("Tides in spring", field("TITLE", "Tides in spring"));
  expect(await findings(file("Tides in autumn", field("TITLE", "Tides in autumn")), old)).toEqual([]);
  expect(await findings(file("Tides in autumn", field("TITLE", "Tides in autumn")), file("Tides in autumn", field("TITLE", "Tides in spring")))).toEqual([]);
  expect(await findings(file("Tides in spring", field("TITLE", "Tides in autumn", ' w:fldLock="1"')), old)).toEqual([]);
  const today = new Date().toISOString().slice(0, 10);
  expect(await findings(file("Tides", field("DATE", today)), file("Tides", field("DATE", "2019-03-01")))).toEqual([]);
});
