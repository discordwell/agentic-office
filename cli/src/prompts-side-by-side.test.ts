// Two prompts in square brackets and in grey, side by side on one line: "[Issue] [Date]". The folder writes them as one
// grey span, [\[Issue\] \[Date\]]{colour 666666}, whose first bracket opens the span and starts no [ ] of the line's look
// or style, in a table's cell and on a body line, so a save reads back the words it wrote.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies } from "./testing/files.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const p = (text: string): string =>
  `<w:p>${text === "" ? "" : `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`}</w:p>`;
const row = (...cells: string[]): string =>
  `<w:tr>${cells.map((c) => `<w:tc><w:tcPr><w:tcW w:w="4500" w:type="dxa"/></w:tcPr>${p(c)}</w:tc>`).join("")}</w:tr>`;
const FORM = `<w:tbl><w:tblPr><w:tblW w:w="9000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="4500"/><w:gridCol w:w="4500"/></w:tblGrid>${row("Site", "The yard by the north sluice")}${row("Issue and date", "")}</w:tbl>${p("The cover has the issue and the date.")}${p("End of form.")}`;
const TWO = "[\\[Issue\\]]{colour 666666} [\\[Date\\]]{colour 666666}";

const body = (file: string): string => join(`${file}.ao`, "body.md");
async function typed(was: string, now: string): Promise<{ file: string; exit: number; text: string }> {
  const file = wordFile("Sluice form.docx", FORM);
  expect((await runAo(["open", file], {})).exit).toBe(0);
  const text = readFileSync(body(file), "utf8");
  expect(text).toContain(was);
  writeFileSync(body(file), text.replace(was, now));
  return { file, ...(await runAo(["save", file], {})) };
}
/** Each run's words with its colour, of the runs that have one. */
const coloured = (file: string): string[] =>
  [...mainXml(file).matchAll(/<w:r>(?:(?!<\/w:r>)[\s\S])*<\/w:r>/gu)].flatMap(([r]) => {
    const colour = /<w:color w:val="(\w+)"/u.exec(r)?.[1];
    const words = /<w:t[^>]*>([^<]*)</u.exec(r)?.[1];
    return colour === undefined ? [] : [`${words ?? ""} ${colour}`];
  });

it.each([
  ["an empty table cell", "| Issue and date |  |", `| Issue and date | ${TWO} |`],
  ["a body line before other words", "The cover has the issue and the date.", `${TWO} stand on the cover of the form.`],
])("are taken as typed in %s, and the file opens again as saved", async (_, was, now) => {
  const { file, exit, text } = await typed(was, now);
  expect(exit, text).toBe(0);
  expect(coloured(file)).toEqual(["[Issue] 666666", "[Date] 666666"]);
  const shown = readFileSync(body(file), "utf8");
  expect(shown).toContain("[\\[Issue\\] \\[Date\\]]{colour 666666}");
  // The line the folder now shows, with a word of it changed, is read as those words.
  writeFileSync(body(file), shown.replace("\\[Date\\]]{", "\\[Day\\]]{"));
  const again = await runAo(["save", file], {});
  expect(again.exit, again.text).toBe(0);
  expect(coloured(file).join(" ")).toMatch(/\[Issue\] 666666.*\[?Day/u);
});
