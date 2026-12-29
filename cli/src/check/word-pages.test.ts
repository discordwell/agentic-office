// What ao check says of a Word file's pages. A stand-in soffice draws them, so each ends where the test has it end.
import { readFileSync } from "node:fs";
import { afterEach, expect, test } from "vitest";
import { faultSaid } from "@agentic-office/service/ao/found";
import { limitOf } from "../limit.ts";
import { cannedSoffice, removeCanned } from "../testing/canned-soffice.ts";
import { removeCopies } from "../testing/files.ts";
import { para, textPdf } from "../testing/toc.ts";
import { wordFile } from "../testing/word.ts";
import { pageFaults } from "./word-pages.ts";

afterEach(() => {
  removeCopies();
  removeCanned();
});

const TEXT = ["Oats", "Rye", "Barley", "Spelt", "Millet", "Maize", "Linseed", "Buckwheat"].map((k) => `${k} is weighed at the gate and stored in the dry bin.`);
const heading = (text: string): string => `<w:p><w:pPr><w:pStyle w:val="Heading1"/><w:keepNext w:val="0"/></w:pPr><w:r><w:t>${text}</w:t></w:r></w:p>`;
const row = (cells: readonly string[]): string => `<w:tr>${cells.map((c) => `<w:tc><w:tcPr><w:tcW w:w="4500" w:type="dxa"/></w:tcPr>${para(c)}</w:tc>`).join("")}</w:tr>`;
const BINS = [["Bin", "Holds"], ["North bin", "oats"], ["South bin", "rye"], ["Loft bin", "spelt"]];
const TABLE = `<w:tbl><w:tblPr><w:tblW w:w="9000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="4500"/><w:gridCol w:w="4500"/></w:tblGrid>${BINS.map(row).join("")}</w:tbl>`;

/** What is said of a file with this body whose pages are drawn so. */
async function said(body: string, pages: string[][], was: { body: string; pages: string[][] } | null = null): Promise<string[]> {
  const bytes = (b: string): Uint8Array => new Uint8Array(readFileSync(wordFile("Feed store.docx", b)));
  const { env } = cannedSoffice([pages, ...(was === null ? [] : [was.pages])].map(textPdf));
  return (await pageFaults(bytes(body), was === null ? null : bytes(was.body), env, limitOf(env))).map(faultSaid);
}

const plain = TEXT.map((t) => para(t)).join("");
const headed = `${TEXT.slice(0, 4).map((t) => para(t)).join("")}${heading("Bins")}${TEXT.slice(4).map((t) => para(t)).join("")}`;
const dated = headed.replace(heading("Bins"), heading("Bins") + para("Spring 2027"));
const tabled = `${TEXT.map((t) => para(t)).join("")}${TABLE}`;
const rows = BINS.map((r) => r.join("  "));

test.for<readonly [string, string, string[][], string[][], string]>([
  ["a last page with one line", plain, [TEXT.slice(0, 7), TEXT.slice(7)], [TEXT],
    'page 2, the last, as LibreOffice ends the pages: it holds only 1 line "Buckwheat is weighed at the gate …". Set "keep with next" (w:keepNext) on the paragraph before, so that it goes along, or gain the room on the page before from empty lines and the space between paragraphs.'],
  ["a heading at a page's foot", headed, [[...TEXT.slice(0, 4), "Bins"], TEXT.slice(4)], [TEXT.slice(0, 4), ["Bins", ...TEXT.slice(4)]],
    'page 1, as LibreOffice ends the pages: its last line is the heading "Bins", and the text under it starts page 2. Set "keep with next" (w:keepNext) on it.'],
  ["a heading and the short line under it at a page's foot", dated, [[...TEXT.slice(0, 4), "Bins", "Spring 2027"], TEXT.slice(4)], [TEXT.slice(0, 4), ["Bins", "Spring 2027", ...TEXT.slice(4)]],
    'page 1, as LibreOffice ends the pages: its last lines are the heading "Bins" and the one short line under it "Spring 2027", and the text under them starts page 2. Set "keep with next" (w:keepNext) on each of them.'],
  ["a table's last row alone", tabled, [[...TEXT, ...rows.slice(0, 3)], rows.slice(3)], [[...TEXT, ...rows]],
    'page 2, as LibreOffice ends the pages: the table "Bin Holds" runs onto it with its last row alone, "Loft bin spelt". Set "keep with next" (w:keepNext) on the paragraphs of the row before it, so that two go over, or make room for it on the page before.'],
])("%s", async ([, body, wrong, right, line]) => {
  expect(await said(body, wrong)).toEqual([line]);
  expect(await said(body, right)).toEqual([]);
  expect(await said(body, wrong, { body, pages: wrong })).toEqual([]);
  expect(await said(body, wrong, { body: `${body}${para("")}`, pages: right })).toEqual([line]);
});

test("nothing is said of pages with tracked changes on them, or with no program to draw them", async () => {
  const tracked = `${plain}<w:p><w:ins w:id="9" w:author="Ash" w:date="2027-01-04T09:00:00Z"><w:r><w:t>Sold.</w:t></w:r></w:ins></w:p>`;
  expect(await said(tracked, [TEXT, ["Sold."]])).toEqual([]);
  const env = { PATH: "" };
  expect(await pageFaults(new Uint8Array(readFileSync(wordFile("Feed store.docx", plain))), null, env, limitOf(env))).toEqual([]);
});
