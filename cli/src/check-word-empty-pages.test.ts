// ao check on a Word file with an empty page between two breaks, where no program is there to draw the pages: a script
// that puts a page break before each part leaves one before a part that has its own.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies } from "./testing/files.ts";
import { para, run } from "./testing/toc.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const BREAK = '<w:p><w:r><w:br w:type="page"/></w:r></w:p>';
const LAST = "What the lock keepers wrote down.";
const own = `<w:p><w:pPr><w:pageBreakBefore/></w:pPr>${run(LAST)}</w:p>`;
const wharves = (...between: readonly string[]): string => wordFile("Wharves.docx", [para("The barges ran on every day but one."), ...between].join(""));
async function said(now: string, old: string): Promise<string[]> {
  const { text } = await runAo(["check", now, "--against", old], { PATH: "" });
  return text.split("\n").filter((l) => l.startsWith("- "));
}

it("names the page between two page breaks, and between one and a paragraph that begins on a new page", async () => {
  const old = wharves(para(LAST));
  expect(await said(wharves(BREAK, BREAK, para(LAST)), old)).toEqual([
    `- before "${LAST}": an empty page stands there, as page breaks follow one another with no words between. Leave one page break of the 2.`,
  ]);
  expect(await said(wharves(BREAK, "<w:p/>", own), old)).toEqual([
    `- before "${LAST}": an empty page stands there, as only empty lines stand between a page break and that paragraph, which begins on a new page by itself. Take out the page break and the empty lines.`,
  ]);
  expect(await said(wharves(BREAK, BREAK, BREAK, para(LAST)), old)).toEqual([expect.stringContaining("2 empty pages stand there, as page breaks follow one another with no words between. Leave one page break of the 3.")]);
});

it("says nothing of one page break, of a page with a picture or a table on it, or of what the old file had", async () => {
  const old = wharves(para(LAST));
  const table = `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol/></w:tblGrid><w:tr><w:tc><w:p/></w:tc></w:tr></w:tbl>`;
  for (const between of [[BREAK], [BREAK, "<w:p/>", "<w:p/>"], [BREAK, table, BREAK], [BREAK, para("Left free for the stamps."), BREAK]]) expect(await said(wharves(...between, para(LAST)), old)).toEqual([]);
  expect(await said(wharves(BREAK, own), old)).toEqual([]);
  expect(await said(wharves(BREAK, BREAK, para(LAST), para("Three more came in.")), wharves(BREAK, BREAK, para(LAST)))).toEqual([]);
});
