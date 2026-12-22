// ao check on a Word file whose pages are drawn: a contents list whose page numbers are not those its headings stand
// on, and a page that a change left with a table's last row alone or with nothing on it.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies } from "./testing/files.ts";
import { drawingInTurn, PAGE_BREAK, para, textPdf, toc, withTocStyles } from "./testing/toc.ts";
import { editStyles, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

type Pages = readonly (readonly string[])[];
/** What ao check says of `now` against `old`, a line a finding, where a layout draws `pages` of it and `before` of the old one. */
async function findings(now: string, old: string, pages: Pages, before: Pages = pages): Promise<string[]> {
  const { text } = await runAo(["check", now, "--against", old], drawingInTurn([textPdf(pages), textPdf(before)]));
  return text.split("\n").filter((l) => l.startsWith("- "));
}

/** A Word file set in the face the drawn pages are set in, as pages drawn in another end elsewhere. */
function lettings(body: string): string {
  const file = wordFile("Lettings.docx", body);
  editStyles(file, (xml) => xml.replaceAll("Calibri", "Helvetica"));
  return file;
}

const HEADS = ["Rent", "Fences", "Water", "Gates"];
const said = (head: string): string => `Terms of the ${head.toLowerCase()}.`;
const file = (numbers: readonly number[]): string =>
  withTocStyles(
    lettings(toc(HEADS.map((h, k) => [1, h, String(numbers[k])] as const)) + HEADS.map((h) => PAGE_BREAK + para(h, "Heading1") + para(said(h))).join("")),
  );
const drawn = (numbers: readonly number[]): string[][] => [HEADS.map((h, k) => `${h} ${numbers[k]}`), ...HEADS.map((h) => [h, said(h)])];

describe("ao check on a Word file's pages", () => {
  it("names the entries of a contents list that give another page than their headings stand on", async () => {
    const right = [2, 3, 4, 5];
    const guessed = [1, 2, 6, 8];
    expect(await findings(file(guessed), file(right), drawn(guessed))).toEqual([
      '- the contents list, as LibreOffice ends the pages: it gives page 1 for "Rent", which is on page 2, page 2 for "Fences", which is on page 3, page 6 for "Water", which is on page 4, and 1 more are off. Write the page each heading stands on, or have Word update the list, as it numbers its pages.',
    ]);
    expect(await findings(file(right), file(right), drawn(right))).toEqual([]);
    // One page off may be another program's page end, and a list as wrong before is none of the change's.
    expect(await findings(file([2, 3, 4, 6]), file(right), drawn([2, 3, 4, 6]))).toEqual([]);
    expect(await findings(file(guessed), file(guessed), drawn(guessed))).toEqual([]);
  });

  it("names a page a change left empty between two others", async () => {
    const pages = (breaks: number): string => lettings(para(said("Rent")) + PAGE_BREAK.repeat(breaks) + para(said("Gates")));
    expect(await findings(pages(2), pages(1), [[said("Rent")], [], [said("Gates")]], [[said("Rent")], [said("Gates")]])).toEqual([
      "- page 2, as LibreOffice ends the pages: it is empty. Take out one of the page breaks before it.",
    ]);
  });
});
