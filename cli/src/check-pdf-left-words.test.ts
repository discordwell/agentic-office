// ao check on what a script's source leaves in the words of a PDF's pages: Markdown's marks, a program's codes, its word
// for no value in a table, and words that hold the place of others.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { drawnPdf, words } from "./testing/drawn-pdf.ts";
import { removeCopies, written } from "./testing/files.ts";
import { notedPdf } from "./testing/noted-pdf.ts";
import { textPdf } from "./testing/page-files.ts";

afterEach(removeCopies);

async function said(now: Uint8Array, was?: Uint8Array): Promise<string[]> {
  const old = was === undefined ? [] : ["--against", written("Yard report, as it was.pdf", was)];
  const { text } = await runAo(["check", written("Yard report.pdf", now), ...old], { PATH: "" });
  return text.split("\n").filter((l) => l.startsWith("- "));
}
const HEAD = words(72, 60, "Report of the yard", "B 16");
const page = (...lines: readonly string[]): string[] => [HEAD, ...lines.map((l, k) => words(72, 100 + 14 * k, l))];
/** A table of three columns, a row a line. */
const table = (...rows: readonly (readonly string[])[]): string[] => [HEAD, ...rows.flatMap((cells, r) => cells.map((c, k) => words(72 + 130 * k, 100 + 18 * r, c)))];

it("names Markdown's marks and a program's codes, each kind once with its pages", async () => {
  const [one, two] = [page("## Oats and barley", "**In all:** 40 tonnes came in, more than in any year before"), page("The <b>lower</b> store is full &amp; locked at night.")];
  expect(await said(drawnPdf([one, two]))).toEqual([
    `- page 1: Markdown's marks stand in the words: "## Oats and barley", "**In all:**". Give the words the look the marks mean, bold, a heading, a table or a link, and take the marks out.`,
    `- page 2: a program's codes stand in the words: "&amp;", "<b>lower</b>". Write what each stands for, a new line for \\n, "&" for &amp;.`,
  ]);
});

it("names a program's word for no value in a table's cell, and not the same word among others", async () => {
  const rows = [["Store", "Tonnes", "Remark"], ["Upper", "nan", "to be weighed"], ["Lower", "31", "full"], ["Middle", "12", "dry"]];
  expect(await said(drawnPdf([table(...rows)]))).toEqual([
    `- page 1: a cell shows "nan", a program's word for no value. Write the value there, or leave the cell empty.`,
  ]);
  expect(await said(drawnPdf([table(...rows.map((r) => r.map((c) => (c === "nan" ? "22" : c === "dry" ? "nan bread" : c))))]))).toEqual([]);
});

it("says nothing of a note's words that stand on the page once the file is flattened", async () => {
  const keys = "/Sub#74ype /FreeText /P {page} /Re#63t [72 500 300 530] /T (Odalys) /Contents (Signed by [Your name], **as sent**) /DA (/Helv 10 Tf 0 g)";
  const lines = ["Report of the yard", "Forty tonnes came in this year."];
  const flat = notedPdf([{ lines: [...lines, "Signed by [Your name], **as sent**"] }]);
  expect(await said(flat, notedPdf([{ lines, notes: [keys] }]))).not.toContainEqual(expect.stringMatching(/name\]" still|Markdown/u));
  expect(await said(flat, notedPdf([{ lines }]))).toEqual([expect.stringContaining("Markdown"), expect.stringContaining('"[Your name]" still')]);
});

it("names words that hold the place of others, but not a form's worth of them", async () => {
  expect(await said(drawnPdf([page("Written by [Your name] on the last day of the month")]))).toEqual([
    `- page 1: "[Your name]" still stands there for the real words. Write those that the request or the file gives, make none up, leave the rest as they stand, and name them in your reply.`,
  ]);
  const form = ["[Your name]", "[Your address]", "[Phone number]", "[Start date]", "[End date]", "[Client name]"];
  expect(await said(drawnPdf([page(...form.map((f) => `Write here: ${f}`))]))).toEqual([]);
});

it("says nothing of what stood there before, nor in a text about such marks", async () => {
  const old = drawnPdf([page("**In all:** 40 tonnes", "Written by [Your name]")]);
  expect(await said(drawnPdf([page("**In all:** 40 tonnes", "Written by [Your name]", "The store is full.")]), old)).toEqual([]);
  expect(await said(drawnPdf([page("How a page is written in Markdown", "**In all:** 40 tonnes")]))).toEqual([]);
});

it.each<[face: string, isNamed: boolean]>([["Helvetica", true], ["CMTT10", false], ["LMTypewriter10-Regular", false]])("takes a program's own notes in a face for code as they are: %s", async (face, isNamed) => {
  const draw = "BT /F9 10 Tf 72 600 Td (## weigh each load) Tj ET";
  const file = textPdf([{ lines: ["How the loads are weighed"], draw, resources: " /Font << /F1 5 0 R /F9 6 0 R >>" }], "", [`<< /Type /Font /Sub#74ype /Type1 /BaseFont /${face} >>`]);
  expect((await said(file)).filter((l) => l.includes("Markdown"))).toHaveLength(isNamed ? 1 : 0);
});
