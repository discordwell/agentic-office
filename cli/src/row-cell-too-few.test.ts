// A row line typed a cell short, as when the cells to clear are taken out with their | signs: it is refused, and the line
// to write instead is the one that was typed, each cell in its own column and an empty cell where one is missing, never
// the words the save was to clear. Pasted as told, it saves.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies } from "./testing/files.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const cell = (text: string, fill = ""): string =>
  `<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/>${fill === "" ? "" : `<w:shd w:val="clear" w:color="auto" w:fill="${fill}"/>`}</w:tcPr><w:p><w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p></w:tc>`;
const row = (...cells: string[]): string => `<w:tr>${cells.join("")}</w:tr>`;
const LOG = `<w:tbl><w:tblPr><w:tblW w:w="9000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>${row(cell("Item"), cell("Made by"), cell("Kept for"))}${row(cell("Gate picture", "F2F2F2"), cell("Tower camera"), cell("40 days"))}${row(cell("Visitor list"), cell("Porter"), cell("one year"))}</w:tbl><w:p/>`;

const body = (file: string): string => join(`${file}.ao`, "body.md");
/** The table's rows in the saved file, each cell's words between | signs. */
const rows = (file: string): string[] =>
  mainXml(file)
    .split("</w:tr>")
    .slice(0, -1)
    .map((r) => r.split("</w:tc>").slice(0, -1).map((c) => [...c.matchAll(/<w:t[ >][^<]*/gu)].map(([t]) => t.replace(/^[^>]*>/u, "")).join("")).join("|"));

it.each([
  ["all cleared", "|  |  |", "[shaded F2F2F2] | | |", "||"],
  ["the first cleared", "| Tower camera | 40 days |", "[shaded F2F2F2] | Tower camera | 40 days |", "|Tower camera|40 days"],
  ["the last cleared and another written anew", "| [shaded F2F2F2] Gate film | Tower camera |", "[shaded F2F2F2] Gate film | Tower camera | |", "Gate film|Tower camera|"],
])("offers the typed line with its empty cell: %s", async (_, typed, offered, saved) => {
  const file = wordFile("Gate log.docx", LOG);
  expect((await runAo(["open", file], {})).exit).toBe(0);
  const line = /^\{\w{6}\} \| \[shaded F2F2F2\] Gate picture .*$/mu;
  const text = readFileSync(body(file), "utf8");
  const anchor = line.exec(text)?.[0].slice(0, 8) ?? "";
  writeFileSync(body(file), text.replace(line, `${anchor} ${typed}`));
  const out = await runAo(["save", file], {});
  expect(out.exit).toBe(1);
  expect(out.text).toContain("This row has 2 cells and had 3.");
  const instead = /write instead: (.*)/u.exec(out.text)?.[1] ?? "";
  expect(instead.replace(/\s+/gu, " ")).toBe(`${anchor} | ${offered}`);
  expect(out.text).not.toContain("Gate picture");
  writeFileSync(body(file), text.replace(line, instead));
  const again = await runAo(["save", file], {});
  expect(again.exit, again.text).toBe(0);
  expect(rows(file)).toEqual(["Item|Made by|Kept for", saved, "Visitor list|Porter|one year"]);
  expect(mainXml(file)).toContain('w:fill="F2F2F2"');
});
