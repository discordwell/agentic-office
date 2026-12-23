// A right tab stop at the edge of the text, as a footer's page number has, stays where it was when the paper or the
// margins change. ao check names it with the place to write, and says nothing of a stop that stood anywhere else.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies } from "./testing/files.ts";
import { para } from "./testing/toc.ts";
import { wordFileWithParts } from "./testing/word.ts";

afterEach(removeCopies);

const [A4, LETTER] = [11906, 12240];
const tabbed = (stops: string, ...words: string[]): string =>
  `<w:p><w:pPr><w:tabs>${stops}</w:tabs></w:pPr>${words.map((w) => `<w:r><w:t xml:space="preserve">${w}</w:t></w:r>`).join("<w:r><w:tab/></w:r>")}</w:p>`;
const stop = (val: string, pos: number): string => `<w:tab w:val="${val}" w:pos="${pos}"/>`;

interface Paper {
  readonly wide: number;
  readonly side?: number;
  /** The stops of its footer, its header's middle one, and a line of the text. */
  readonly right: number;
  readonly middle: number;
  readonly price: number;
}
/** The rules of a ferry on this paper. */
const rules = (name: string, { wide, side = 1134, right, middle, price }: Paper): string =>
  wordFileWithParts(
    name,
    `${para("The ferry runs from April to October, and stays in its shed for the rest of the year.")}${tabbed(stop("right", price), "A bicycle", "2.50")}<w:sectPr><w:headerReference w:type="default" r:id="rIdH"/><w:footerReference w:type="default" r:id="rIdF"/><w:pgSz w:w="${wide}" w:h="15840"/><w:pgMar w:top="1134" w:right="${side}" w:bottom="1134" w:left="${side}" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr>`,
    [
      { id: "rIdH", file: "header1.xml", kind: "header", blocks: tabbed(stop("center", middle), "", "Weir ferry") },
      { id: "rIdF", file: "footer1.xml", kind: "footer", blocks: tabbed(stop("right", right), "Rules", "Page 1") },
    ],
  );
const said = async (now: string, was: string): Promise<string[]> => (await runAo(["check", now, "--against", was], {})).text.split("\n").filter((l) => l.includes("tab stop"));

it("ao check names in one line the stops that a change of the paper left at the old edge and middle of the text", async () => {
  const was = rules("Ferry.docx", { wide: A4, right: 9638, middle: 4819, price: 9638 });
  const on = { wide: LETTER, right: 9638, middle: 4819, price: 9638 };
  expect(await said(rules("Ferry-letter.docx", on), was)).toEqual([
    '- the header, the footer and the line "A bicycle 2.50": the right tab stop still stands at 9638, where the text ended on the page as it was, and the text is 9972 wide now, in twentieths of a point: what stands at it ends 0.23 in short of the right margin. Set w:pos: the right one from 9638 to 9972 (on the lines themselves) and the centre one from 4819 to 4986 (on the line itself).',
  ]);
  const narrow = { ...on, wide: A4, side: 1440 };
  expect(await said(rules("Ferry-margins.docx", narrow), was)).toEqual([expect.stringMatching(/ends 0\.4[23] in past the right margin\. Set w:pos: the right one from 9638 to 9026 /u)]);
  expect(await said(rules("Ferry-mended.docx", { wide: LETTER, right: 9972, middle: 4986, price: 9972 }), was)).toEqual([]);
});

it("ao check says nothing of stops that stood elsewhere before, nor where the text is as wide as it was", async () => {
  const own = { right: 9000, middle: 3000, price: 5000 };
  expect(await said(rules("Ferry-letter.docx", { wide: LETTER, ...own }), rules("Ferry.docx", { wide: A4, ...own }))).toEqual([]);
  const same = { wide: A4, right: 9638, middle: 4819, price: 9638 };
  expect(await said(rules("Ferry-same.docx", same), rules("Ferry.docx", { ...same, price: 5000 }))).toEqual([]);
});
