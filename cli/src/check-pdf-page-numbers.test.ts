// ao check on a PDF whose pages went elsewhere: the numbers printed on them, and those a viewer shows beside them.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { words } from "./testing/drawn-pdf.ts";
import { removeCopies, written } from "./testing/files.ts";
import { textPdf } from "./testing/page-files.ts";

afterEach(removeCopies);

const CROPS = ["Barley", "Oats", "Rye", "Spelt", "Millet", "Buckwheat"];
/** A page of the book about one crop, with this number printed at its foot. */
const page = (crop: string, number: string) => ({ lines: [`${crop} was sown in the field by the river.`, `It took two people with one cart to bring the ${crop.toLowerCase()} in.`, `The ${crop.toLowerCase()} was threshed in the barn before the frost.`], draw: number === "" ? "" : words(300, 760, number, "F1 9") });
/** Two pages of front matter, then the crops. */
const BOOK = [page("The harvest book", "i"), page("The list of fields", "ii"), ...CROPS.map((c, k) => page(c, String(k + 1)))];
const LABELS = " /PageLabels << /Nums [0 << /S /r >> 2 << /S /D >>] >>";

async function findings(now: Uint8Array, was: Uint8Array): Promise<string[]> {
  const { text } = await runAo(["check", written("Harvest.pdf", now), "--against", written("Harvest, as it was.pdf", was)], { PATH: "" });
  return text.split("\n").filter((l) => l.startsWith("- "));
}
const moved = [...BOOK.slice(0, 3), ...BOOK.slice(5, 6), ...BOOK.slice(3, 5), ...BOOK.slice(6)];
const slipped = [...BOOK.slice(0, 4), page("A field that was forgotten", ""), ...BOOK.slice(4)];

it("names printed numbers that are out of their order since a page was moved", async () => {
  expect(await findings(textPdf(moved), textPdf(BOOK))).toEqual([
    "- the pages: the numbers printed on them run 1, 4, 2, 3 and 5 now, as pages stand elsewhere than they did. Print the numbers anew in the pages' order, or say in your reply that they are those of the file as it was.",
  ]);
  expect(await findings(textPdf(slipped), textPdf(BOOK))).toEqual([]);
  expect(await findings(textPdf(moved), textPdf(moved))).toEqual([]);
});

it("names page labels that stayed on their places where a page was put in, and labels that are gone", async () => {
  expect(await findings(textPdf(slipped, LABELS), textPdf(BOOK, LABELS))).toEqual([
    '- page 6: a viewer calls it page "4" now, where "3" is printed on it, and 3 more so: the file\'s page labels stayed on the places they had. Set the labels again as the pages print them (PyMuPDF: `doc.set_page_labels([{"startpage": 0, "style": "r", "firstpagenum": 1}, …])`, one entry for each run of numbers).',
  ]);
  expect(await findings(textPdf(BOOK), textPdf(BOOK, LABELS))).toEqual([expect.stringMatching(/^- page 1: a viewer calls it page "1" now, where "i" is printed on it, and 7 more so: the file's own page labels are gone\./u)]);
  expect(await findings(textPdf(slipped, " /PageLabels << /Nums [0 << /S /r >> 2 << /S /D >> 4 << /P (2a) >> 5 << /S /D /St 3 >>] >>"), textPdf(BOOK, LABELS))).toEqual([]);
});
