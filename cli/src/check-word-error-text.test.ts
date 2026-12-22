// ao check on a Word file that prints an error where a field found nothing: in a contents list, a reference, a header or
// words a program wrote for them, whichever language it is in; and nothing for an error the old file prints too, or for
// words that only look like one.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { copied, removeCopies } from "./testing/files.ts";
import { begin, fld, para, run, withTocStyles, WORD_TOC } from "./testing/toc.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

async function findings(now: string, old?: string): Promise<string[]> {
  const { text } = await runAo(["check", now, ...(old === undefined ? [] : ["--against", old])], { PATH: "" });
  return text.split("\n").filter((l) => l.startsWith("- "));
}

const field = (instr: string, shows: string): string => `${begin(instr)}${run(shows)}${fld("end")}`;
const p = (...runs: string[]): string => `<w:p>${runs.join("")}</w:p>`;
const head = (words: string): string => para(words, "Heading1") + para(`Terms of the ${words.toLowerCase()}.`);
const HEADS = ["Rent", "Water", "Fences", "Gates", "Paths"];

/** Lettings of five parts, their list giving `pages`. */
const listed = (pages: (k: number) => string): string =>
  withTocStyles(
    wordFile(
      "Lettings.docx",
      HEADS.map(
        (h, k) =>
          `<w:p><w:pPr><w:pStyle w:val="TOC1"/></w:pPr>${k === 0 ? begin(WORD_TOC) : ""}${run(h)}<w:r><w:tab/></w:r>${field(` PAGEREF _Toc${k} \\h `, pages(k))}${k === 4 ? fld("end") : ""}</w:p>`,
      ).join("") + HEADS.map(head).join(""),
    ),
  );

it("names the entries of a contents list that print an error for their page, once", async () => {
  const now = listed((k) => (k === 0 ? "1" : "Error! Bookmark not defined."));
  const line =
    '- the contents list: 4 entries print "Error! Bookmark not defined." where the page number goes: "Water", "Fences", "Gates" and 1 more. Write its entries again from the headings, each with its page.';
  expect(await findings(now, listed(() => "1"))).toEqual([line]);
  expect(await findings(now)).toEqual([line]);
  expect(await findings(now, copied(now, "was.docx"))).toEqual([]);
});

it("names a reference by what it shows, in any language, and only those the old file did not show", async () => {
  const text = (...rows: string[]): string => wordFile("Lettings.docx", [head("Rent"), ...rows].join(""));
  const lost = (before: string, shows: string): string => p(run(before), field(" REF _Ref7 \\r \\h ", shows), run(" of the terms."));
  const one = lost("Water is paid as in ", "Fehler! Verweisquelle konnte nicht gefunden werden.");
  expect(await findings(text(one), text(para("Water is paid each month.")))).toEqual([
    '- the text: it prints "Fehler! Verweisquelle konnte nicht gefunden werden." in "Water is paid as in of the terms.". Write the number or the words of the place it means there, and lead its field to a bookmark that is in the file.',
  ]);
  const page = p(run("Gates are on page "), field(" PAGEREF _Toc9 \\h ", "Viga! Järjehoidjat pole määratletud."));
  expect(await findings(text(one, page), text(one))).toEqual([
    '- the text: it prints "Viga! Järjehoidjat pole määratletud." in "Gates are on page". Write the number or the words of the place it means there, and lead its field to a bookmark that is in the file.',
  ]);
});

it("names LibreOffice's error, which opens as a heading may, where the place the reference names is not in the file", async () => {
  const now = wordFile("Lettings.docx", head("Rent") + p(run("Water is paid as in "), field(" REF _Ref7 \\h ", "Fehler: Verweis nicht gefunden"), run(".")));
  expect(await findings(now)).toEqual([
    '- the text: it prints "Fehler: Verweis nicht gefunden" in "Water is paid as in .". Write the number or the words of the place it means there, and lead its field to a bookmark that is in the file.',
  ]);
});

it("names an error a program wrote as plain words, in the text and in a footer", async () => {
  const old = wordFile("Lettings.docx", head("Rent"), para("Lettings"));
  const now = wordFile("Lettings.docx", head("Rent") + para("Error! Bookmark not defined."), para("Page Error! Reference source not found."));
  expect(await findings(now, old)).toEqual([
    '- the text: it prints "Error! Bookmark not defined.". Write the number or the words it stands for there.',
    '- a header or footer: it prints "Error! Reference source not found." in "Page". Write the number or the words it stands for there.',
  ]);
});

it("says nothing of words that speak of an error, or of a reference to a heading that has an exclamation mark", async () => {
  const marked = (id: number, words: string): string =>
    `<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:bookmarkStart w:id="${id}" w:name="_Ref${id}"/><w:r><w:t>${words}</w:t></w:r><w:bookmarkEnd w:id="${id}"/></w:p>`;
  const heads = marked(8, "Stop! Wet paint") + marked(9, "Error: the pump stops");
  const now = wordFile(
    "Lettings.docx",
    [
      heads,
      p(run("See "), field(" REF _Ref8 \\h ", "Stop! Wet paint"), run(" and "), field(" REF _Ref9 \\h ", "Error: the pump stops"), run(".")),
      para('Where Word prints "Error! Bookmark not defined." press F9.'),
      para("Error! The pump stops when the tank is empty."),
    ].join(""),
  );
  expect(await findings(now, wordFile("Lettings.docx", heads))).toEqual([]);
});
