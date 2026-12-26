// ao check on words of a PDF's page in nearly the colour of the band they stand on, as in a table's heading row that a
// script filled and whose words it left black.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { drawnPdf, words } from "./testing/drawn-pdf.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

async function said(now: Uint8Array, was?: Uint8Array): Promise<string[]> {
  const old = was === undefined ? [] : ["--against", written("Yields, as sent.pdf", was)];
  return (await runAo(["check", written("Yields.pdf", now), ...old], { PATH: "" })).text.split("\n").filter((l) => l.startsWith("- "));
}
/** A table whose heading row, 100 to 120 down the page, is filled in `fill` with its words in `ink`, each as PDF writes a colour. */
const table = (fill: string, ink: string, ...more: readonly string[]): Uint8Array =>
  drawnPdf([
    [
      `q ${fill} rg 72 672 400 20 re f Q`,
      ...["Crop", "Tonnes", "Store"].map((h, k) => `q ${ink} rg ${words(80 + 130 * k, 114, h, "B 10")} Q`),
      ...["Oats", "31", "Upper"].map((c, k) => words(80 + 130 * k, 134, c)),
      ...more,
    ],
  ]);
const [NAVY, SKY, BLACK, WHITE] = ["0.12 0.22 0.39", "0.75 0.87 0.95", "0 0 0", "1 1 1"];

it("names a heading row's words left black on dark blue, and none that show on theirs", async () => {
  expect(await said(table(NAVY, BLACK))).toEqual([
    `- page 1: the words "Crop", "Tonnes" and "Store" are black on #1f3863, too dark to read well. Set them white (ReportLab: a Paragraph in a table's cell takes its colour from its own style, not from the table's TEXTCOLOR).`,
  ]);
  expect(await said(table(NAVY, WHITE))).toEqual([]);
  expect(await said(table(SKY, BLACK))).toEqual([]);
});

it("names white words on a pale band", async () => {
  expect(await said(table(SKY, WHITE))).toEqual([expect.stringContaining('the words "Crop", "Tonnes" and "Store" are white on #bfdef2, too light to read well. Give them a darker colour')]);
});

it("names new words written black on a dark band whose own words are white, with how the program that edits takes a colour", async () => {
  expect(await said(table(NAVY, WHITE, words(410, 114, "Weighed", "B 10")), table(NAVY, WHITE))).toEqual([
    '- page 1: the words "Weighed" are black on #1f3863, too dark to read well. Set them white (PyMuPDF: `color=(1, 1, 1)`).',
  ]);
});

it("says nothing of colours that stood on one another in the file before", async () => {
  expect(await said(table(NAVY, BLACK, words(80, 300, "Weighed by the store")), table(NAVY, BLACK))).toEqual([]);
});
