// Several letters typed into one Word file: ao check says where one begins right under the one before, and says nothing
// of letters with a page each, of one letter, of a letter that a longer text quotes, and of samples in a guide.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies } from "./testing/files.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const para = (t: string, props = ""): string => `<w:p>${props === "" ? "" : `<w:pPr>${props}</w:pPr>`}${t === "" ? "" : `<w:r><w:t xml:space="preserve">${t}</w:t></w:r>`}</w:p>`;
const PAGE = '<w:p><w:r><w:br w:type="page"/></w:r></w:p>';
const SECTION = '<w:p><w:pPr><w:sectPr><w:pgSz w:w="11906" w:h="16838"/></w:sectPr></w:pPr></w:p>';
const NAMES = ["Tove", "Ysanne", "Wendel", "Ottar"];
const letter = (name: string, first = "", close = "Yours sincerely,"): string =>
  para(`${name} Quill`, first) +
  ["2 Tannery Row", "3 March 2031", `Dear ${name},`, "Thank you for your help with the roof of the old mill, which is dry again since last week.", close, "Halvard Brisk"].map((t) => para(t)).join("");
const letters = (n: number): string[] => NAMES.slice(0, n).map((name) => letter(name));

async function said(body: string, old?: string): Promise<string[]> {
  const now = wordFile("Letters.docx", body);
  const { text } = await runAo(["check", now, ...(old === undefined ? [] : ["--against", wordFile("Letters.docx", old)])], { PATH: "" });
  return text.split("\n").filter((l) => /letters stand/u.test(l));
}

it("names letters that begin right under the one before, and how many do", async () => {
  expect(await said(letters(3).join(""))).toEqual([
    "- the text: 3 letters stand in it one after the other, all but the first with no page break before them. Begin each on a page of its own, so that they print one by one (python-docx: `paragraph_format.page_break_before = True` on its first line).",
  ]);
  expect(await said(letters(2).join(""))).toEqual([expect.stringContaining("2 letters stand in it one after the other, the second with no page break before it.")]);
  const [a = "", b = "", c = "", d = ""] = letters(4);
  expect(await said(a + b + PAGE + c + d)).toEqual([expect.stringContaining("4 letters stand in it one after the other, 2 of them with no page break before them.")]);
});

it("says nothing of letters with a page each, by whatever makes it", async () => {
  expect(await said(letters(3).join(PAGE))).toEqual([]);
  expect(await said(letters(3).join(SECTION))).toEqual([]);
  expect(await said(NAMES.map((name) => letter(name, "<w:pageBreakBefore/>")).join(""))).toEqual([]);
});

it("says nothing where the file held them so before", async () => {
  const old = letters(3).join("");
  expect(await said(old.replace("last week", "last month"), old)).toEqual([]);
  expect(await said(old, letters(1).join(""))).toHaveLength(1);
});

it("says nothing of one letter, nor of letters that a longer text holds", async () => {
  expect(await said(letter("Tove"))).toEqual([]);
  expect(await said(para("What we wrote to the two of them in March, and what came of it, is set out here for the meeting in May of the whole trust.") + letters(2).join(""))).toEqual([]);
  expect(await said(letters(2).join(para("The second went out a week later, as nobody at the mill had an address for the person who had led the work on the roof.")))).toEqual([]);
});

it("says nothing of samples with a heading or a caption each, nor of letters still to be filled in", async () => {
  const under = (head: (k: number) => string): string => letters(3).map((l, k) => head(k) + l).join("");
  expect(await said(under((k) => para(`${k + 1}. Thanks for help, kind ${k + 1}`, '<w:pStyle w:val="Heading2"/>')))).toEqual([]);
  expect(await said(under((k) => para(`Letter ${k + 1}: thanks`)))).toEqual([]);
  expect(await said(under((k) => para(`Sample ${k + 1}`)))).toEqual([]);
  expect(await said(["[Name]", "[Name]"].map((n) => letter(n)).join(""))).toEqual([]);
  expect(await said(["«First»", "«First»"].map((n) => letter(n)).join(""))).toEqual([]);
});

it("names letters that each stand under the name of whom they are to, with a title over them all, and no samples so", async () => {
  const [title, heading] = ["Title", "Heading1"].map((s) => `<w:pStyle w:val="${s}"/>`);
  const set = (over: string, head: (name: string) => string): string =>
    para(over, title) + NAMES.slice(0, 3).map((name) => para(head(name), heading) + letter(name).replace(para(`${name} Quill`), "")).join("");
  expect(await said(set("Thanks to those who helped with the roof", (name) => `${name} Quill`))).toEqual([
    expect.stringContaining("3 letters stand in it one after the other, all but the first with no page break before them."),
  ]);
  expect(await said(set("Sample letters of thanks", (name) => `${name} Quill`))).toEqual([]);
  expect(await said(set("Thanks to those who helped with the roof", (name) => `Kind words, ${NAMES.indexOf(name) + 1}`))).toEqual([]);
});
