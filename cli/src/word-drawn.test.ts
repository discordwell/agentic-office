// What a save of a Word file says Word will draw wrong of what it made, measured from the file with nothing drawn: words
// a row of a fixed height cuts off or holds by a hair, a heading left alone over a new page, a table wider than its page
// and a word that its column breaks.
import { afterEach, expect, it } from "vitest";
import { cell, file, grid, p } from "@agentic-office/calls/testing/word-folder";
import { HEADING, para } from "@agentic-office/calls/testing/word";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

/** The save of the text with words written over: what it says, each line of it by the first words of its row. */
async function saved(path: string, ...pairs: readonly (readonly [was: string | RegExp, now: string])[]): Promise<string> {
  editBody(path, (all) => all.map((l) => pairs.reduce((t, [was, now]) => t.replace(was, now), l)));
  const r = await runAo(["save", path], {});
  expect(r.exit, r.text).toBe(0);
  return r.text.replace(/body\.md line (\d+)(?=:)/gu, (_, n: string) => (bodyLines(path)[Number(n) - 1] ?? "").replace(/\{\w+\} ?|\[[^\]]*\] ?|\|/gu, "").trim().split(" ")[0] ?? "");
}
async function opened(bytes: Uint8Array): Promise<string> {
  const path = written("Greenhouse.docx", bytes);
  expect((await runAo(["open", path], {})).exit).toBe(0);
  return path;
}
/** The lines under a head of what a save said. */
const under = (text: string, head: string): string[] => {
  const all = text.split("\n");
  const at = all.findIndex((l) => l.startsWith(head));
  const end = all.findIndex((l, k) => k > at && !l.startsWith("- "));
  return at < 0 ? [] : all.slice(at + 1, end < 0 ? all.length : end);
};
const [MADE, BEFORE, HAIR] = ["Word will draw these wrong, made by this save", "Word will still draw these wrong, as it did before", "Whole as measured here, by a hair, since this save"];

/** A row of two cells in Arial 10 pt, whose lines are 11.5 pt high: `high` in twentieths of a point, exactly or at least; `up`: the first cell's words run up the page. */
const row = (high: number, label: string, job: string, { up = false, grows = false } = {}): string => {
  const words = (text: string): string =>
    para(`<w:r><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:sz w:val="20"/></w:rPr><w:t>${text}</w:t></w:r>`, { props: '<w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/>' });
  const one = (width: number, more: string, text: string): string => `<w:tc><w:tcPr><w:tcW w:w="${width}" w:type="dxa"/>${more}</w:tcPr>${words(text)}</w:tc>`;
  return `<w:tr><w:trPr><w:trHeight w:val="${high}"${grows ? "" : ' w:hRule="exact"'}/></w:trPr>${one(567, up ? '<w:textDirection w:val="btLr"/>' : "", label)}${one(2900, "", job)}</w:tr>`;
};
const plan = (...rows: readonly string[]): Uint8Array =>
  file(p("Plan"), `<w:tbl><w:tblPr><w:tblW w:w="3467" w:type="dxa"/><w:tblLayout w:type="fixed"/></w:tblPr><w:tblGrid><w:gridCol w:w="567"/><w:gridCol w:w="2900"/></w:tblGrid>${rows.join("")}</w:tbl>`, p("End."));

it("words that a row of a fixed height cuts off or holds by a hair are named once with the height they need, upright ones too", async () => {
  // Two lines in the second column, the first of which has not a letter's room left.
  const tight = "Water the tomatoes and tie in the long shoots to the wires";
  const path = await opened(plan(row(500, "A", "water"), row(500, "B", "feed"), row(500, "C", "prune", { grows: true }), row(1120, "One", "sow", { up: true }), row(1000, "Two", "air", { up: true })));
  const text = await saved(path, ["water", tight], ["feed", "one ¶ two ¶ three"], ["prune", "one ¶ two ¶ three"], ["One", "Wednesday"], ["Two", "Wednesday"]);
  expect(under(text, MADE)).toEqual([expect.stringMatching(/^- B: cell 2 needs 3 lines.*25 pt.*cuts off/u), expect.stringMatching(/^- Wednesday: the upright words of cell 1 need 18\.6 mm along a row 17\.6 mm high.*\[height 21 mm\]/u)]);
  expect(under(text, HAIR)).toEqual([expect.stringMatching(/^- A: cell 2 fits by a hair.*2 lines, 23 pt, in a row exactly 25 pt high/u), expect.stringMatching(/^- Wednesday: the upright words of cell 1 fit by a hair.*18\.6 mm along a row 19\.8 mm high; \[height 21 mm\]/u)]);
  const next = await saved(path, ["End.", "The end."]);
  expect([MADE, BEFORE, HAIR].flatMap((head) => under(next, head))).toEqual([]);
});

it("a row cut off before the save, whose words the save writes anew, is said to have been so before", async () => {
  const path = await opened(plan(row(330, "A", "Water the tomatoes and tie in the long shoots to the wires")));
  const text = await saved(path, ["tomatoes", "peppers"]);
  expect([under(text, MADE), under(text, BEFORE)]).toEqual([[], [expect.stringMatching(/^- A: cell 2 needs 2 lines/u)]]);
});

it("a heading that a save leaves alone over a new page is named, and one its style keeps with the next line is not", async () => {
  const brk = '<w:p><w:r><w:br w:type="page"/></w:r></w:p>';
  const path = await opened(file(p("Welcome."), brk, p("Bring gloves.")));
  expect(under(await saved(path, ["Welcome.", "# Food safety"]), MADE)).toEqual([expect.stringMatching(/^- #: the line after the heading starts a new page/u)]);
  const apart = await opened(file(p("Fees", HEADING), p("Bring gloves.")));
  expect(under(await saved(apart, ["Bring", "Wear"]), MADE)).toEqual([]);
});

it("a table that a save makes wider than its page is named with widths that fit, and a word its column breaks with widths that keep it whole", async () => {
  const path = await opened(file(p("Rates"), grid('<w:tblW w:w="9000" w:type="dxa"/><w:tblLayout w:type="fixed"/>', cell("Boat") + cell("Registration") + cell("Fee")), p("End.")));
  const WIDTHS = /widths [^\]]*(?=\])/u;
  const [wide, broken] = ["Wider than its page, as saved", "Words a narrow column breaks, as saved"];
  const first = await saved(path, [WIDTHS, "widths 300 pt, 200 pt, 200 pt"]);
  expect(under(first, wide)).toEqual([expect.stringMatching(/the table is 700 pt wide where the page's text is 451 pt, so its last column runs off the page: \[widths 193 pt, 128 pt, 128 pt\]/u)]);
  const fitted = await saved(path, [WIDTHS, "widths 193 pt, 128 pt, 128 pt"]);
  expect([under(fitted, wide), under(fitted, broken)]).toEqual([[], []]);
  const narrow = await saved(path, [WIDTHS, "widths 200 pt, 30 pt, 100 pt"]);
  expect(under(narrow, broken)).toEqual([expect.stringMatching(/column 2, 30 pt wide, is narrower than "Registration", which Word breaks into "Regi" and "stration": \[widths 176 pt, 66 pt, 88 pt\]/u)]);
  const whole = await saved(path, [WIDTHS, "widths 176 pt, 66 pt, 88 pt"]);
  expect([under(whole, wide), under(whole, broken)]).toEqual([[], []]);
});
