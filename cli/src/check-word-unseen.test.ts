// ao check on a Word file with words in the colour of what is behind them: in white on the page, in a header row whose
// dark fill was taken off, in black on black; and nothing where a fill, a mark or a drawing is behind white words, where
// words are hidden on purpose, or where the old file hid the same words.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { copied, removeCopies } from "./testing/files.ts";
import { para } from "./testing/toc.ts";
import { withStyles, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

async function findings(now: string, old?: string): Promise<string[]> {
  const { text } = await runAo(["check", now, ...(old === undefined ? [] : ["--against", old])], { PATH: "" });
  return text.split("\n").filter((l) => l.startsWith("- "));
}

const OPENING = para("Boats moor by the stern.");
const WHITE = '<w:color w:val="FFFFFF"/>';
const run = (words: string, rPr = ""): string => `<w:r><w:rPr>${rPr}</w:rPr><w:t xml:space="preserve">${words}</w:t></w:r>`;
const p = (runs: string, pPr = ""): string => `<w:p><w:pPr>${pPr}</w:pPr>${runs}</w:p>`;
const shd = (fill: string): string => `<w:shd w:val="clear" w:color="auto" w:fill="${fill}"/>`;
const LEDGER =
  '<w:style w:type="table" w:styleId="Ledger"><w:name w:val="Ledger"/><w:tblStylePr w:type="firstRow">' +
  `<w:rPr>${WHITE}</w:rPr><w:tcPr>${shd("1F3A5F")}</w:tcPr></w:tblStylePr></w:style>`;

/** Mooring rules with a table of piers in a style whose first row is white on dark blue, its first cells with `tcPr`. */
function piers(tcPr: string, tblPr = ""): string {
  const cell = (words: string, own: string): string => `<w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/>${own}</w:tcPr>${para(words)}</w:tc>`;
  const row = (words: readonly string[], own: string): string => `<w:tr>${words.map((w) => cell(w, own)).join("")}</w:tr>`;
  const file = wordFile(
    "Rules.docx",
    `${OPENING}<w:tbl><w:tblPr><w:tblStyle w:val="Ledger"/><w:tblW w:w="0" w:type="auto"/>${tblPr}<w:tblLook w:val="0020" w:firstRow="1"/></w:tblPr>` +
      `<w:tblGrid>${'<w:gridCol w:w="2000"/>'.repeat(4)}</w:tblGrid>${row(["Pier", "Depth", "Boats", "Contact"], tcPr)}${row(["A", "2.4 m", "12", "Marta"], "")}</w:tbl>`,
  );
  withStyles(file, LEDGER);
  return file;
}

it("names words in white on the page, with the old file and without it", async () => {
  const now = wordFile("Rules.docx", OPENING + p(run("Fees are due ") + run("each ", WHITE) + run("month", WHITE) + run(".")));
  const line = '- the text: "each month" is there and nobody sees it: white on white. Give the words the colour of the text beside them.';
  expect(await findings(now, wordFile("Rules.docx", OPENING))).toEqual([line]);
  expect(await findings(now)).toEqual([line]);
  expect(await findings(now, copied(now, "was.docx"))).toEqual([]);
});

it("names a table's header row that its style writes in white once the fill behind it is taken off", async () => {
  expect(await findings(piers(shd("auto")), piers(""))).toEqual([
    '- a table: "Pier", "Depth", "Boats" and 1 more are there and nobody sees them: white on white. Fill the cells behind in a colour the words can be read on, or give the words the colour of the text.',
  ]);
  expect(await findings(piers(""))).toEqual([]);
  // A shade of the whole table lies behind them.
  expect(await findings(piers(shd("auto"), shd("1F3A5F")))).toEqual([]);
});

it("names words written in black on black, and not those Word turns white there by itself", async () => {
  const dark = (rPr: string): string => wordFile("Rules.docx", OPENING + p(run("No fires on the pier", rPr), shd("000000")));
  expect(await findings(dark('<w:color w:val="000000"/>'), wordFile("Rules.docx", OPENING))).toEqual([
    '- the text: "No fires on the pier" is there and nobody sees it: black on black. Give the words the colour of the text beside them.',
  ]);
  expect(await findings(dark('<w:color w:val="auto"/>'))).toEqual([]);
  expect(await findings(dark(""))).toEqual([]);
});

it("says nothing of white words on something dark, or hidden on purpose", async () => {
  const box =
    '<w:r><w:drawing><wp:anchor xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" behindDoc="1"><wp:extent cx="5000000" cy="900000"/><wp:wrapNone/><wp:docPr id="3" name="Band"/></wp:anchor></w:drawing></w:r>';
  const rows = [
    p(run("Night berths", `<w:highlight w:val="darkBlue"/>${WHITE}`)),
    p(run("Day berths", WHITE + shd("1F3A5F"))),
    p(run("Long berths", WHITE), shd("1F3A5F")),
    p(run("Old berths", `<w:vanish/>${WHITE}`)),
    p(run("\\s1\\ \\d1\\", WHITE)),
  ];
  expect(await findings(wordFile("Rules.docx", OPENING + rows.join("")))).toEqual([]);
  expect(await findings(wordFile("Rules.docx", p(`${box}${run("Mooring rules", WHITE)}`) + OPENING))).toEqual([]);
});
