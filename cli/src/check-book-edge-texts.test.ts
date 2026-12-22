// ao check on a sheet's header or footer that its margin has too little room for, so that it prints over the cells.
import { afterEach, expect, it } from "vitest";
import { writeXlsx, XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { withPart } from "./testing/book-part.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const TOP = "&amp;14Moorings at the upper quay_x000a_&amp;11Season 2027, as paid by March_x000a_Harbour office";
const FOOT = "Paid means paid in full.\nLengths are over all.\nBerths 60 to 70 lie dry.\nHarbour office\nPage &amp;P";
const MARGINS = '<pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/>';
const MARGIN = { top: 0.75, bottom: 0.75 };

/** Sheet "Moorings": berths and their boats in two columns at the left, with this header and footer. */
function book(header: string, footer: string, margin = MARGIN, berths = 70): string {
  const s = new XSheet("Moorings");
  s.line(1, 1, [{ v: "Berth" }, { v: "Boat" }]);
  for (let r = 2; r <= berths + 1; r++) s.line(r, 1, [{ v: `Berth ${r - 1}` }, { v: `Boat no. ${r * 7}` }]);
  const page = `<pageMargins left="0.7" right="0.7" top="${margin.top}" bottom="${margin.bottom}" header="0.3" footer="0.3"/><headerFooter><oddHeader>${header}</oddHeader><oddFooter>${footer}</oddFooter></headerFooter>`;
  return written("Moorings.xlsx", withPart(writeXlsx({ title: "Moorings", sheets: [s], names: [], date1904: false }), "xl/worksheets/sheet1.xml", MARGINS, page));
}

it("names a header and a footer that run into the cells, and the margins that keep them clear", async () => {
  const check = async (now: string, ...old: string[]): Promise<string[]> =>
    (await runAo(["check", now, ...old.flatMap((o) => ["--against", o])], { PATH: "" })).text.split("\n").filter((l) => l.startsWith("- "));
  const plain = (): string => book("&amp;LMoorings", "&amp;CPage &amp;P");
  const both = (margin = MARGIN): string => book(`&amp;L${TOP}`, `&amp;L${FOOT}`, margin);
  for (const lines of [await check(both()), await check(both(), plain())]) {
    expect(lines).toEqual([expect.stringMatching(/A1.*: the page's header of 3 lines/u), expect.stringMatching(/: the page's footer of 5 lines/u)]);
    const [top = 0, bottom = 0] = lines.map((l) => Number(/margin to ([\d.]+) inches/u.exec(l)?.[1]));
    expect(await check(both({ top, bottom }))).toEqual([]);
  }
  expect(await check(both(), both())).toEqual([]);
  // Nothing stands under the header at the right, nor over the footer of a page half full.
  expect(await check(book(`&amp;R${TOP}`, `&amp;L${FOOT}`, MARGIN, 20))).toEqual([]);
});
