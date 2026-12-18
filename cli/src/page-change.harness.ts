// A save that makes an A4 page Letter, which is 50 pt shorter: a table of five rows that sat whole at the foot of
// page 1 now runs onto page 2, and the receipt names it at its ⟦table⟧ line, as LibreOffice lays the pages out. A
// table of six rows may break across pages by the save's own rule (keptWhole), so the receipt names none. It runs the
// real soffice, SOFFICE or the one on the PATH.
import { afterEach, beforeAll, expect, it } from "vitest";
import { sofficeOf } from "@agentic-office/host/soffice";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies } from "./testing/files.ts";
import { wordFile } from "./testing/word.ts";

let env: NodeJS.ProcessEnv = {};
beforeAll(() => {
  const real = sofficeOf(process.env);
  if (real === null) throw new Error("the harness needs LibreOffice: set SOFFICE to its soffice");
  env = { PATH: process.env["PATH"] ?? "", SOFFICE: real };
});
afterEach(removeCopies);

const para = (text: string): string => `<w:p><w:r><w:t>${text}</w:t></w:r></w:p>`;
const cell = (text: string): string =>
  `<w:tc><w:tcPr><w:tcW w:w="4513" w:type="dxa"/></w:tcPr>${para(text)}</w:tc>`;
/**
 * Rows of words that differ in more than their figures: page-lines.ts reads a line whose words but figures repeat on
 * half the pages as a running head and leaves it out.
 */
const ROWS = [
  ["Apples", "Picked in May"],
  ["Pears", "Kept in the cold store"],
  ["Plums", "Sold by the box"],
  ["Grapes", "Washed twice"],
  ["Lemons", "From the south"],
  ["Melons", "Cut on the day"],
];
const GRID =
  '<w:tblPr><w:tblW w:w="9026" w:type="dxa"/><w:tblLayout w:type="fixed"/></w:tblPr><w:tblGrid><w:gridCol w:w="4513"/><w:gridCol w:w="4513"/></w:tblGrid>';
const row = (words: string[]): string =>
  `<w:tr><w:trPr><w:cantSplit/></w:trPr>${cell(words[0] ?? "")}${cell(words[1] ?? "")}</w:tr>`;
/** A table of the first `rows` rows. */
const table = (rows: number): string => `<w:tbl>${GRID}${ROWS.slice(0, rows).map(row).join("")}</w:tbl><w:p/>`;
/**
 * `lines` one-line paragraphs, then a table of `rows` rows: in the starter's Normal (Calibri 11, line 1.08, 8 pt after)
 * each line and each row takes about 22.5 pt, so 30 of them fill 675 pt, which an A4 page's 698 pt of text holds and a
 * Letter page's 648 pt does not.
 */
const body = (lines: number, rows: number): string =>
  [...Array.from({ length: lines }, (_, k) => para(`Note ${k + 1} on the stock.`)), table(rows)].join("");

const toLetter = (lines: string[]): string[] =>
  lines.map((l) => (l.includes("⟦end of the document⟧") ? l.replace("A4", "Letter") : l));

it("names a table the change to Letter takes from the foot of page 1 onto page 2", async () => {
  const file = wordFile("Guide.docx", body(25, 5));
  await runAo(["open", file], env);
  editBody(file, toLetter);
  const saved = await runAo(["save", file], env);
  expect(saved.exit).toBe(0);
  const at = bodyLines(file).findIndex((l) => l.includes("⟦table")) + 1;
  expect(saved.text).toContain("Since the page's size or margins changed");
  expect(saved.text).toContain(
    `body.md line ${at}: the table now runs from page 1 onto page 2, where it sat on page 1 before`,
  );
});

it("names no table of six rows, which may break across pages", async () => {
  const file = wordFile("Guide.docx", body(24, 6));
  await runAo(["open", file], env);
  editBody(file, toLetter);
  const saved = await runAo(["save", file], env);
  expect(saved.exit).toBe(0);
  expect(saved.text).not.toContain("Since the page's size or margins changed");
});

it("names no table that stays on its page", async () => {
  const file = wordFile("Guide.docx", body(4, 5));
  await runAo(["open", file], env);
  editBody(file, toLetter);
  const saved = await runAo(["save", file], env);
  expect(saved.exit).toBe(0);
  expect(saved.text).not.toContain("Since the page's size or margins changed");
});
