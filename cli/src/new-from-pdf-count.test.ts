// ao new <file.docx> --from <file.pdf> counts: the words the PDF's pages show, taken from the page's characters and not
// from the lines the file was read from, are held against the finished file's words and the receipt's, and one that is
// in neither is named with its page. A file that holds every word says nothing of it.
import { randomBytes } from "node:crypto";
import { readFileSync } from "node:fs";
import { pdfiumEngine } from "@agentic-office/runtime/pdf";
import { lostSaid, lostWords, wordFromPdfBytes } from "@agentic-office/service/ao/word-from-pdf";
import { afterAll, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { drawnPdf, rule, words } from "./testing/drawn-pdf.ts";
import { removeCopies, written } from "./testing/files.ts";

afterAll(removeCopies);
const MS = 120_000;

/** Two pages of a table's rows, the last row alone at the top of the second, under a line of body text on the first. */
const pages = (last: readonly [string, string], more: readonly string[] = []): string[][] => {
  const row = (k: number, a: string, b: string): string[] => [words(77, 112 + 20 * k, a), words(217, 112 + 20 * k, b), rule(72, 118 + 20 * k, 312, 118 + 20 * k)];
  const plants = ["thyme", "sage", "mint", "dill", "leek", "kale", "chard", "oats"];
  return [
    [words(72, 80, "What was sown in the spring, and how many came up."), rule(72, 98, 312, 98), ...plants.flatMap((p, k) => row(k, p, String(41 + 9 * k)))],
    [rule(72, 58, 312, 58), words(77, 72, last[0]), words(217, 72, last[1]), rule(72, 78, 312, 78), ...more, words(72, 120, "What is left goes to the shed.")],
  ];
};

const readBytes = (bytes: Uint8Array) => {
  const engine = pdfiumEngine();
  const entropy = { bytes: (n: number) => new Uint8Array(randomBytes(n)) };
  return wordFromPdfBytes(bytes, engine, entropy, { file: "a.docx", source: "a.pdf" }).finally(() => engine.close());
};

it("a figure in a table's last row, alone at the top of a page, is in the file, and nothing is said lost", async () => {
  const pdf = written("sown.pdf", drawnPdf(pages(["frost", "140"])));
  const docx = pdf.replace(/\.pdf$/u, ".docx");
  const out = await runAo(["new", docx, "--from", pdf], { PATH: "" });
  expect(out.exit, out.text).toBe(0);
  // The row is the table's last, after the first page's eight.
  const body = readFileSync(`${docx}.ao/body.md`, "utf8");
  expect(body).toMatch(/\| frost \| (?:\[right-aligned\] )?140 \|\n\{\w+\} (?:\[[^\]]*\] )?What is left/u);
  expect(body).toContain("9 rows × 2 columns");
  expect(out.text).not.toContain("Lost:");
}, MS);

it("a word of the PDF that is in neither the file nor the receipt is named with its page", async () => {
  const pdf = written("sown.pdf", drawnPdf(pages(["frost", "140"])));
  const docx = pdf.replace(/\.pdf$/u, ".docx");
  expect((await runAo(["new", docx, "--from", pdf], { PATH: "" })).exit).toBe(0);
  const file = new Uint8Array(readFileSync(docx));
  // The same pages with a figure more, a word more and another figure in the last row than the file was made from.
  const read = await readBytes(drawnPdf(pages(["frost", "152"], [words(400, 72, "thyme"), words(400, 90, "Counted twice")])));
  if (!read.ok) throw new Error(read.why);
  const lost = lostWords(read.count, file, []);
  expect(lost).toEqual([
    { page: 2, text: "152" },
    { page: 2, text: "thyme" },
    { page: 2, text: "Counted" },
    { page: 2, text: "twice" },
  ]);
  expect(lostSaid(lost)).toEqual([
    'Lost: 4 words of the PDF are not in the Word file, and ao left them out by a fault of its own: page 2 "152", "thyme", "Counted" and "twice". Read those places in the PDF and put the words in.',
  ]);
  expect(lostSaid([])).toEqual([]);
}, MS);

it("a word whose letters are in the file in pieces, blanks between, is named with its page", async () => {
  const pdf = written("sown.pdf", drawnPdf(pages(["fro s t", "140"])));
  const docx = pdf.replace(/\.pdf$/u, ".docx");
  expect((await runAo(["new", docx, "--from", pdf], { PATH: "" })).exit).toBe(0);
  const read = await readBytes(drawnPdf(pages(["frost", "140"])));
  if (!read.ok) throw new Error(read.why);
  expect(lostSaid(lostWords(read.count, new Uint8Array(readFileSync(docx)), []))).toEqual([
    "Parted by blanks: 1 word of the PDF stands in pieces in the Word file, by a fault of ao's own: page 2 \"fro s t\". Take the blanks out of it.",
  ]);
}, MS);
