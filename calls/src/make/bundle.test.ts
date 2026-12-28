// make, a PDF of others' pages: their order, the list in front with its links and bookmarks, the number on each page.
import { expect, test } from "vitest";
import { make, type MadePdf, type PdfBundle } from "../index.ts";
import { pdf as drawn } from "../pdf/testing/pdf.ts";
import { bookmarksSeen, pagesSeen, pdf, shades } from "../testing/pdf.ts";
import { para, run, word } from "../testing/word.ts";

const NOW = new Date("2027-03-02T09:00:00Z");
const RULES = pdf([[["The loft is swept weekly.", 72, 72]], [["The gate is shut at dusk.", 72, 72]]], { bookmark: "Gate" });
const FEES = pdf([[["A gig costs 27.", 72, 72], ["Fees 2027", 280, 806]]]);
async function bound(ask: Omit<PdfBundle, "as">): Promise<MadePdf> {
  const r = await make({ as: "pdf", now: NOW, ...ask });
  if (!r.ok) throw new Error(JSON.stringify(r.refused));
  return r;
}
const words = async (file: Uint8Array): Promise<string[][]> => (await pagesSeen(file)).map((p) => p.words.map((w) => w.text));

test("papers stand one after another, with the pages asked for in their order", async () => {
  const made = await bound({ papers: [{ file: FEES, name: "Fees" }, { file: RULES, name: "Rules", pages: [2, 1] }] });
  expect(await words(made.file)).toEqual([["A gig costs 27.", "Fees 2027"], ["The gate is shut at dusk."], ["The loft is swept weekly."]]);
  expect([made.pages, made.papers]).toEqual([3, [{ name: "Fees", page: 1, pages: 1 }, { name: "Rules", page: 2, pages: 2 }]]);
});

test("each paper has a bookmark over its own without a list too, in any letters, and one without a name has none", async () => {
  const made = await bound({ papers: [{ file: RULES, name: "Правила" }, { file: FEES, name: "Fees", pages: [1, 1] }, { file: FEES, name: "" }] });
  expect(await bookmarksSeen(made.file)).toEqual([{ title: "Правила", page: 1, under: [{ title: "Gate", page: 1, under: [] }] }, { title: "Fees", page: 3, under: [] }]);
});

test("a list in front names each paper and its page, a line of it leads there, and so does a bookmark over the paper's own", async () => {
  const made = await bound({ papers: [{ file: RULES, name: "House rules" }, { file: FEES, name: "Fees" }], contents: { title: "Papers" }, author: "Ann Teal" });
  const [list] = await pagesSeen(made.file);
  expect(list?.words.map((w) => w.text.replace(/^[ .]+$/u, "…"))).toEqual(["Papers", "House rules", "…", "2", "Fees", "…", "4"]);
  expect(list?.links).toEqual([2, 4]);
  expect(await bookmarksSeen(made.file)).toEqual([{ title: "Papers", page: 1, under: [] }, { title: "House rules", page: 2, under: [{ title: "Gate", page: 2, under: [] }] }, { title: "Fees", page: 4, under: [] }]);
  expect(made.papers.map((p) => p.page)).toEqual([2, 4]);
  expect(Buffer.from(made.file).toString("latin1")).toMatch(/\/Author \(Ann Teal\)|\/Author <416E6E205465616C>/u);
});

test("each page has its number at the foot, clear of what it prints there, on a turned page too", async () => {
  const turned = pdf([[["Sideways", 72, 72]]], { keys: "/Rotate 90" });
  const made = await bound({ papers: [{ file: RULES, name: "Rules" }, { file: FEES, name: "Fees" }, { file: turned, name: "Map" }], numbers: { first: "Page 1 of 9" } });
  const pages = await pagesSeen(made.file);
  expect(pages.map((p) => p.words.at(-1)?.text)).toEqual(["Page 1 of 4", "Page 2 of 4", "Page 3 of 4", "Page 4 of 4"]);
  const [, , fees, map] = pages.map((p) => p.words.at(-1));
  // "Fees 2027" stands on the baseline 36 of its page.
  expect(Math.abs((fees?.y ?? 36) - 36)).toBeGreaterThan(10);
  // Shown upright on a page turned by a quarter, the foot is the right edge of the paper as it lies in the file.
  expect(map?.x).toBeGreaterThan(540);
  expect(made.notes).toEqual([]);
});

test("a long list goes on over as many pages as it needs, and counts them", async () => {
  const made = await bound({ papers: Array.from({ length: 60 }, (_, k) => ({ file: FEES, name: `Fees of year ${k + 1}` })), contents: { title: "Papers" }, numbers: { first: "1" } });
  const pages = await pagesSeen(made.file);
  expect(pages[0]?.words.map((w) => w.text)).toEqual(expect.arrayContaining(["Papers", "Fees of year 1", "1"]));
  expect(made.papers[0]?.page).toBe(pages.length - 59);
  expect(pages.flatMap((p) => p.links)).toEqual(made.papers.map((p) => p.page));
  // The list says the numbers that the papers' pages show.
  const said = pages.slice(0, pages.length - 60).flatMap((p) => p.words.map((w) => w.text).filter((w) => /^\d+$/u.test(w)));
  expect(said.map(Number).toSorted((a, b) => a - b)).toEqual([1, 2, ...made.papers.map((x) => x.page)]);
});

test.each([
  ["- 1 -", "- 3 -", "2"],
  ["Page 1 out of 9", "Page 3 out of 3", "2"],
  ["2027-001", "2027-003", "2027-002"],
  ["Part 2, page 1", "Part 2, page 3", "2"],
])("numbers from %s go on to %s, and the list says %s", async (first, last, listed) => {
  const made = await bound({ papers: [{ file: RULES, name: "Rules" }], contents: { title: "Papers" }, numbers: { first } });
  const pages = await words(made.file);
  expect(pages.at(-1)?.at(-1)).toBe(last);
  expect(pages[0]).toContain(listed);
});

test("a number is white on a dark page, and one that a page has no room for is told", async () => {
  const dark = drawn([{ drawn: "0.1 0.1 0.2 rg 0 0 595 842 re f" }]);
  const under = drawn([{ on: [{ box: [0, 700, 595, 142], keys: "/Subtype /Widget /FT /Tx /T (Remarks)" }] }]);
  const small = pdf([[]], { keys: "/CropBox [0 0 20 20]" });
  const made = await bound({ papers: [{ file: dark, name: "Night" }, { file: under, name: "Form" }, { file: small, name: "Stamp" }], numbers: { first: "Page 1" } });
  expect(made.notes.map((n) => [n.code, /\d+/u.exec(n.said)?.[0]])).toEqual([["number_over_words", "2"], ["number_cut", "3"]]);
  expect((await shades(made.file)).slice(0, 2)).toEqual([1, 0]);
});

test("a name with letters written as two signs or with odd blanks is shown as one would write it", async () => {
  const made = await bound({ papers: [{ file: FEES, name: "Mu\u0308ller,\u00a0Nr.\t5" }], contents: { title: "Papers" } });
  expect((await words(made.file))[0]).toContain("Müller, Nr. 5");
});

test("what is no PDF, a page that is not there and letters that no reader has are refused, each by its place", async () => {
  const codes = async (ask: Omit<PdfBundle, "as">): Promise<unknown[]> => {
    const r = await make({ as: "pdf", ...ask });
    return r.ok ? [] : r.refused.map((x) => [x.edit, x.code]);
  };
  expect(await codes({ papers: [{ file: RULES, name: "Rules" }, { file: word(para(run("Fees"))), name: "Fees" }] })).toEqual([[1, "no_pdf"]]);
  expect(await codes({ papers: [{ file: RULES, name: "Rules" }, { file: FEES, name: "Fees", pages: [2] }] })).toEqual([[1, "no_such_page"]]);
  expect(await codes({ papers: [{ file: RULES, name: "Rules", pages: [1.5] }] })).toEqual([[0, "no_such_page"]]);
  expect(await codes({ papers: [{ file: RULES, name: "Правила" }], contents: { title: "Papers" } })).toEqual([[null, "letters_missing"]]);
});
