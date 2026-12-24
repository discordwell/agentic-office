// A page left half empty because the picture after its text went to the next page: ao check names it. A page that is
// short because a new section starts on the next one is not named.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { drawnPdf, words } from "./testing/drawn-pdf.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const LINE = "The boats go out in turn and come back in turn, and whoever is last ties up the ferry.";
const text = (from: number, lines: number): string[] => Array.from({ length: lines }, (_, k) => words(72, from + 14 * k, LINE));
/** A chart of ten bars, 330 pt high, from 60 pt down the page. */
const CHART = Array.from({ length: 10 }, (_, k) => `0.2 0.4 0.6 rg ${80 + 40 * k} 452 30 ${330 - 12 * k} re f 0 g`);
const FULL = text(60, 48);

async function said(next: readonly string[]): Promise<string[]> {
  const file = written("Ferry report.pdf", drawnPdf([FULL, text(60, 26), next, FULL, FULL]));
  const { text: out } = await runAo(["check", file], {});
  return out.split("\n").filter((l) => l.startsWith("- "));
}

it("names a page left half empty by a picture that went to the next one", async () => {
  expect(await said([...CHART, ...text(420, 24)])).toEqual([
    "- page 2: the lower 45 % of the page is empty, as the picture at the head of page 3 did not fit under its text. Let the text that comes after the picture run on before it, where the picture is named by its number.",
  ]);
});

it("says nothing of a page that ends its section", async () => {
  expect(await said([words(72, 60, "Winter", "B 14"), ...text(90, 45)])).toEqual([]);
});

it("says nothing where the next page begins with lines of text that have boxes round some of their words", async () => {
  const boxed = Array.from({ length: 6 }, (_, k) => [words(72, 72 + 56 * k, `${LINE.slice(0, 74)}.`), `90 ${792 - 76 - 56 * k} 60 16 re S`]).flat();
  expect(await said([...boxed, ...text(420, 24)])).toEqual([]);
});
