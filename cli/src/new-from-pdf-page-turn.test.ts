// ao new <file.docx> --from <file.pdf>: a paragraph the end of a page cuts goes on in the Word file as one; a line that
// ended before the page's edge, with room for the next page's first word, or a line set in other type, does not run
// into what the next page starts with. The pages are drawn by hand.
import { afterAll, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { drawnPdf, words } from "./testing/drawn-pdf.ts";
import { removeCopies, written } from "./testing/files.ts";
import { wordFactsOf } from "./testing/pdf-word.ts";

afterAll(removeCopies);
const MS = 120_000;

/** The paragraphs the pages drawn are made into. */
async function paragraphs(pages: readonly (readonly string[])[]): Promise<string[]> {
  const pdf = written("drawn.pdf", drawnPdf(pages));
  const docx = pdf.replace(/\.pdf$/u, ".docx");
  const out = await runAo(["new", docx, "--from", pdf], { PATH: "" });
  expect(out.exit, out.text).toBe(0);
  return wordFactsOf(docx).paragraphs.map((p) => p.text);
}

/** Lines of body text from `down`, 14 pt apart. */
const text = (down: number, ...lines: string[]): string[] => lines.map((l, k) => words(72, down + 14 * k, l, "F 11"));

it("a line that ended before the edge of its page does not run into the next page's first line", async () => {
  const all = await paragraphs([
    [
      ...text(690, "The oars are counted when the boat comes in, and a count that does not come out at eight is", "written down in the book."),
      ...text(730, "Owed for the hire: 1250 euros"),
    ],
    [...text(72, "The next boat goes out at nine"), ...text(100, "It is held by two while the third steps in.")],
  ]);
  expect(all.slice(1)).toEqual([
    "Owed for the hire: 1250 euros",
    "The next boat goes out at nine",
    "It is held by two while the third steps in.",
  ]);
}, MS);

it("a paragraph the page's end cuts is one, and a small note at a page's foot does not run into the next page", async () => {
  const all = await paragraphs([
    text(716, "The oars are counted when the boat comes in, and a count that does not come out at eight is", "written down in the book by the door, with the day and the name of whoever was the last to"),
    [
      ...text(72, "hold them."),
      ...text(640, "The boat is washed on the slope before it is carried up, and turned over on the two beams that", "stand by the wall."),
      words(72, 730, "The beams were set by the first crew of the boat, who built the slope and laid the stones at its foot in a dry summer", "F 8"),
    ],
    [...text(72, "Two boats are out on the river today, and both of them are to be back before the lamps are lit", "on the bridge.")],
  ]);
  expect(all).toEqual([
    "The oars are counted when the boat comes in, and a count that does not come out at eight is written down in the book by the door, with the day and the name of whoever was the last to hold them.",
    "The boat is washed on the slope before it is carried up, and turned over on the two beams that stand by the wall.",
    "The beams were set by the first crew of the boat, who built the slope and laid the stones at its foot in a dry summer",
    "Two boats are out on the river today, and both of them are to be back before the lamps are lit on the bridge.",
  ]);
}, MS);
