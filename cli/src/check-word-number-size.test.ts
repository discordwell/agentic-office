// ao check on a Word file whose footer shows the page number in another size than the words around it; and nothing
// where the sizes are the same, where the field's own code states the words' size, or for a number that stands apart.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { copied, removeCopies } from "./testing/files.ts";
import { begin, fld, para } from "./testing/toc.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

async function findings(now: string, old?: string): Promise<string[]> {
  const { text } = await runAo(["check", now, ...(old === undefined ? [] : ["--against", old])], { PATH: "" });
  return text.split("\n").filter((l) => l.startsWith("- "));
}

const sized = (size: number, inner: string): string => `<w:r><w:rPr><w:sz w:val="${size * 2}"/></w:rPr>${inner}</w:r>`;
const words = (size: number, text: string): string => sized(size, `<w:t xml:space="preserve">${text}</w:t>`);
const simple = (code: string, run: string): string => `<w:fldSimple w:instr="${code}">${run}</w:fldSimple>`;
const file = (...line: string[]): string => wordFile("Rules.docx", para("Boats moor by the stern."), `<w:p>${line.join("")}</w:p>`);

it("names a page number larger than its words, with the old file and without it", async () => {
  const now = file(words(8, "Mooring rules, page "), simple("PAGE", words(11, "1")), words(8, " of "), simple("NUMPAGES", words(11, "4")));
  const said = "- the header: the page number stands there in 11 pt among words of 8 pt. Give the run in the page number's field the size of those words.";
  expect(await findings(now)).toEqual([said]);
  expect(await findings(now, file(words(8, "Mooring rules")))).toContain(said);
  expect(await findings(now, copied(now, "was.docx"))).toEqual([]);
});

it("says nothing of one size, of a field whose code states it, or of a number that stands apart", async () => {
  expect(await findings(file(words(8, "Page "), simple("PAGE", words(8, "1"))))).toEqual([]);
  const code = sized(8, '<w:instrText xml:space="preserve"> PAGE </w:instrText>');
  expect(await findings(file(words(8, "Page "), fld("begin"), code, fld("separate"), words(11, "1"), fld("end")))).toEqual([]);
  expect(await findings(file(words(8, "Mooring rules | "), `${begin(" PAGE ")}${words(14, "1")}${fld("end")}`))).toEqual([]);
});
