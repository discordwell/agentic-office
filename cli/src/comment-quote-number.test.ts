// A comment on words its line holds several times. The refusal's longer quote is found once, so it saves the first
// time, or there is none where sentences repeat whole; and "#2" after the quote names the second place, a row's places
// counted along its cells.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, inserted, removeCopies } from "./testing/files.ts";
import { para } from "./testing/toc.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const REPEATED = "We pay a fee now. We pay a fee now. We pay a fee now.";

const words = (xml: string): string =>
  [...xml.matchAll(/<w:t(?: [^>]*)?>([^<]*)<\/w:t>/gu)].map((m) => m[1] ?? "").join("");

/** Each comment's words in the file, with the words of the document before them. */
function commented(file: string): { readonly before: string; readonly on: string }[] {
  const xml = mainXml(file);
  return [...xml.matchAll(/<w:commentRangeStart w:id="(\d+)"\/>/gu)].map((m) => {
    const end = xml.indexOf(`<w:commentRangeEnd w:id="${m[1] ?? ""}"/>`);
    return { before: words(xml.slice(0, m.index)), on: words(xml.slice(m.index, end)) };
  });
}

/** A file of these blocks, opened, with `lines` put under the line that holds `under`, and saved. */
async function saved(
  blocks: string,
  under: string,
  ...lines: readonly string[]
): Promise<{ readonly file: string; readonly text: string; readonly exit: number }> {
  const file = wordFile("Dues.docx", blocks);
  expect((await runAo(["open", file], {})).exit).toBe(0);
  editBody(file, inserted(under, ...lines));
  return { file, ...(await runAo(["save", file], {})) };
}

it.each([
  ["Late fee is due in May. Late fee is due in June.", "fee is due", "fee is due in May"],
  ["We pay a fee in May, and they repay a fee in June.", "a fee", "We pay a fee"],
  ["The keeper of the north store signs the book. The keeper of the north store signs the list.", "north", "north store signs the book"],
])("offers a longer quote that is found once and saves: %s", async (text, quote, longer) => {
  const first = await saved(para(text), text, `  ↳ comment on "${quote}": Which one?`);
  expect(first.exit).toBe(1);
  expect(first.text).toContain(`as comment on "${longer}".`);

  editBody(first.file, (lines) => lines.map((l) => l.replace(`on "${quote}":`, `on "${longer}":`)));
  expect((await runAo(["save", first.file], {})).exit).toBe(0);
  expect(commented(first.file)).toEqual([{ before: text.slice(0, text.indexOf(longer)), on: longer }]);
});

it("offers the place's number alone where whole sentences repeat, and the number saves on that place", async () => {
  const { file, text, exit } = await saved(para(REPEATED), REPEATED, '  ↳ comment on "a fee": Which one?');
  expect(exit).toBe(1);
  expect(text).toMatch(/"a fee" is in this line 3 times, #1 "…We pay a fee now.*" and #2 .*, as comment on "a fee" #2 for the second\.$/mu);

  editBody(file, (lines) => lines.map((l) => l.replace('on "a fee":', 'on "a fee" #2:')));
  const next = await runAo(["save", file], {});
  expect(next.exit).toBe(0);
  expect(next.text).toContain('comment on "a fee" #2: Which one?');
  expect(commented(file)).toEqual([{ before: "We pay a fee now. We pay ", on: "a fee" }]);
});

it("counts a row's places along its cells, and a new line's along the line", async () => {
  const cells = ["a fee, a fee", "a fee then"].map((t) => `<w:tc><w:tcPr><w:tcW w:w="4500" w:type="dxa"/></w:tcPr>${para(t)}</w:tc>`);
  const grid = '<w:tblGrid><w:gridCol w:w="4500"/><w:gridCol w:w="4500"/></w:tblGrid>';
  const row = await saved(`<w:tbl><w:tblPr/>${grid}<w:tr>${cells.join("")}</w:tr></w:tbl>${para("End.")}`, "a fee then", '  ↳ comment on "a fee" #3: Which one?');
  expect(row.exit).toBe(0);
  expect(commented(row.file)).toEqual([{ before: "a fee, a fee", on: "a fee" }]);

  const line = await saved(para("Dues."), "Dues.", REPEATED, '  ↳ comment on "a fee" #3: Which one?');
  expect(line.exit).toBe(0);
  expect(commented(line.file)).toEqual([{ before: "Dues.We pay a fee now. We pay a fee now. We pay ", on: "a fee" }]);
});

it("refuses a number past the last place, with how many the line holds", async () => {
  const past = await saved(para(REPEATED), REPEATED, '  ↳ comment on "a fee" #4: Which one?');
  expect(past.exit).toBe(1);
  expect(past.text).toContain('"a fee" is in this line 3 times, so it has no #4: write the number of the one you mean, #1 to #3');
  const once = await saved(para("We pay in May."), "We pay", '  ↳ comment on "May" #2: Which one?');
  expect(once.text).toContain('"May" is in this line once, so it has no #2: take the #2 out');
});
