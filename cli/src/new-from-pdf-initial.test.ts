// A paragraph of a PDF whose first letter is set two or three lines high, its text beginning beside the letter's top:
// the letter is the first of its word, in the text ao open lays out and in the Word file ao new --from makes. A large
// letter that heads the lines beside it, as in a list of words by their first letter, stays a line of its own.
import { readFileSync } from "node:fs";
import { afterAll, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { drawnPdf, words } from "./testing/drawn-pdf.ts";
import { removeCopies, written } from "./testing/files.ts";
import { wordFactsOf } from "./testing/pdf-word.ts";

afterAll(removeCopies);
const MS = 120_000;

const REST = [
  words(72, 142, "Each tool goes back to its hook the same evening, and the lamp by the door is put out by", "F 12"),
  words(72, 156, "whoever leaves last.", "F 12"),
];

/** The Word file's paragraphs and the words of the page ao open lays out, of a page of these operators. */
async function read(ops: readonly string[]): Promise<{ word: string[]; page: string }> {
  const pdf = written("gate.pdf", drawnPdf([ops]));
  const docx = pdf.replace(/\.pdf$/u, ".docx");
  const made = await runAo(["new", docx, "--from", pdf], { PATH: "" });
  expect(made.exit, made.text).toBe(0);
  await runAo(["open", pdf], { PATH: "" });
  return {
    word: wordFactsOf(docx).paragraphs.map((p) => p.text),
    page: readFileSync(`${pdf}.ao/pages/01.md`, "utf8"),
  };
}

it("a letter two lines high is the first of its paragraph", async () => {
  const { word, page } = await read([
    words(72, 114, "T", "F 32"),
    words(94, 100, "he gate stands open from April to October, and the keys are kept by the warden who", "F 12"),
    words(94, 114, "lives beside it. A boat may lie at the steps for an hour, but no longer, as the ferry", "F 12"),
    words(72, 128, "needs them.", "F 12"),
    ...REST,
  ]);
  const whole =
    "The gate stands open from April to October, and the keys are kept by the warden who lives beside it. A boat may lie at the steps for an hour, but no longer, as the ferry needs them.";
  expect(word[0]).toBe(whole);
  expect(page).toContain("The gate stands open");
}, MS);

it("a letter that is a word keeps the blank the page draws after it", async () => {
  const { word } = await read([
    words(72, 128, "A", "B 50"),
    words(110, 100, " boat may lie at the steps for an hour, but no longer, as the ferry needs them, and", "F 12"),
    words(110, 114, "the warden, who lives beside the gate and keeps the keys from April to October, may", "F 12"),
    words(110, 128, "send it off.", "F 12"),
    ...REST,
  ]);
  expect(word[0]).toBe(
    "A boat may lie at the steps for an hour, but no longer, as the ferry needs them, and the warden, who lives beside the gate and keeps the keys from April to October, may send it off.",
  );
}, MS);

it("a letter the file draws after its text, and with no blank, is a word where the page has the next one by itself", async () => {
  const { word } = await read([
    words(110, 100, "boat may lie at the steps for an hour, but no longer, as the ferry needs them, and", "F 12"),
    words(110, 114, "the warden, who lives beside the gate and keeps the keys from April to October, may", "F 12"),
    words(110, 128, "send the boat off.", "F 12"),
    words(72, 128, "A", "B 50"),
    ...REST,
  ]);
  expect(word[0]).toBe(
    "A boat may lie at the steps for an hour, but no longer, as the ferry needs them, and the warden, who lives beside the gate and keeps the keys from April to October, may send the boat off.",
  );
}, MS);

it("a letter over a list of words is a line of its own", async () => {
  const { page } = await read([
    words(72, 114, "B", "F 32"),
    words(98, 100, "Boathook, on the wall by the door", "F 12"),
    words(98, 114, "Bucket, under the bench", "F 12"),
    ...REST,
  ]);
  expect(page).not.toContain("BBoathook");
}, MS);
