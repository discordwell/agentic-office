// Marks that a program sets on a PDF's pages, "DRAFT" across each: ao check names one that lies unseen under a page's
// white ground or its scanned picture, and one drawn over the words with nothing to see them through. One that shows
// and leaves the words to be read is not named, nor is one that the page had.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { drawnPdf, picture, turned, words } from "./testing/drawn-pdf.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const GROUND = "q 1 g 0 0 612 792 re f Q";
const LINES = Array.from({ length: 24 }, (_, k) => words(72, 90 + 24 * k, `${k + 1}. The keeper of the slipway checks the ropes each morning and writes what they find.`, "F 11"));
/** A mark across the page, in a grey between 0, black, and 1. */
const mark = (text = "DRAFT", grey = 0.85): string => `q ${grey} g ${turned(210, 480, 45, text, "B 60")} Q`;

async function said(now: readonly string[], was: readonly string[] | null): Promise<string[]> {
  const file = written("Slipway.pdf", drawnPdf([now]));
  const { text } = await runAo(["check", file, ...(was === null ? [] : ["--against", written("Slipway before.pdf", drawnPdf([was]))])], { PATH: "" });
  return text.split("\n").filter((l) => l.startsWith("- "));
}

const UNSEEN =
  '- page 1: "DRAFT" lies under the page\'s own drawing, where nobody sees it. Draw it after the page\'s own drawing, see-through so that the words under it can be read (pypdf: page.merge_page(mark); PyMuPDF: overlay=True).';

it("names a mark set under the page's white ground, and one set under a scan's picture", async () => {
  expect(await said([mark(), GROUND, ...LINES], [GROUND, ...LINES])).toEqual([UNSEEN]);
  const scan = picture(0, 0, 612, 792);
  expect(await said([mark(), scan], [scan])).toEqual([UNSEEN]);
});

it("names a mark drawn over the words with nothing to see them through", async () => {
  expect(await said([GROUND, ...LINES, mark()], [GROUND, ...LINES])).toEqual([
    expect.stringMatching(/^- page 1: "DRAFT" is drawn over the page's words with nothing to see them through, and hides parts of "\S+", "\S+", "\S+" and \d+ more\. Draw it see-through \(reportlab: setFillAlpha\(0\.2\); PyMuPDF: fill_opacity=0\.2\), or before the page's own drawing\.$/u),
  ]);
});

it("says nothing of a mark behind the words, nor of either that the page had", async () => {
  expect(await said([mark(), ...LINES], LINES)).toEqual([]);
  expect(await said([mark(), GROUND, ...LINES, words(72, 700, "Kept by the harbour office.")], [mark(), GROUND, ...LINES])).toEqual([]);
  expect(await said([...LINES, mark(), words(72, 700, "Kept by the harbour office.")], [...LINES, mark()])).toEqual([]);
});

it("names a mark that a change drew over as words that lie under something still", async () => {
  expect(await said([...LINES.slice(0, 2), mark(), GROUND, ...LINES], [...LINES.slice(0, 2), mark()])).toContainEqual(expect.stringContaining('"DRAFT" lies under what is drawn over it, where anyone can copy it out.'));
});
