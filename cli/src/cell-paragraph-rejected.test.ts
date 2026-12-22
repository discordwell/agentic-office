// Paragraphs typed with changes tracked at the end of a table cell, then rejected: the cell holds what it held, and is
// the same cell, where the save that rejected them was refused by its own check.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies } from "./testing/files.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const p = (text: string): string =>
  `<w:p><w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;
const cell = (...lines: string[]): string =>
  `<w:tc><w:tcPr><w:tcW w:w="4500" w:type="dxa"/></w:tcPr>${lines.map(p).join("")}</w:tc>`;
const ROWS = `<w:tr>${cell("Boat")}${cell("Berth")}</w:tr><w:tr>${cell("Heron")}${cell("North", "By the steps")}</w:tr>`;
const BODY = `${p("Moorings")}<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="4500"/><w:gridCol w:w="4500"/></w:tblGrid>${ROWS}</w:tbl>${p("Ask at the hut.")}`;

const cells = (file: string): string[][] =>
  [...mainXml(file).matchAll(/<w:tc>[\s\S]*?<\/w:tc>/gu)].map(([c]) =>
    [...c.matchAll(/<w:p[ >][\s\S]*?<\/w:p>/gu)].map(([x]) => x.replace(/<[^>]*>/gu, "")),
  );
async function saved(file: string, edit: (l: string) => string, ...args: string[]): Promise<void> {
  editBody(file, (ls) => ls.map(edit));
  const done = await runAo(["save", file, ...args], {});
  expect(done.exit, done.text).toBe(0);
}

it.each([
  ["one", "Heron ¶ Paid to May"],
  ["two", "Heron ¶ Paid to May ¶ Owner away"],
])("%s typed at the end of a cell and rejected leaves the cell as it was", async (_, typed) => {
  const file = wordFile("Moorings.docx", BODY);
  expect((await runAo(["open", file], {})).exit).toBe(0);
  const row = bodyLines(file).find((l) => l.includes("Heron"));
  await saved(file, (l) => l.replace("Heron", typed), "--track");
  expect(cells(file)[2]).toEqual(typed.split(" ¶ "));
  await saved(file, (l) => l.replace(/^(\s*↳ your) pending (?!: all)/u, "$1 reject "));
  expect(cells(file)).toEqual([["Boat"], ["Berth"], ["Heron"], ["North", "By the steps"]]);
  expect(mainXml(file)).not.toContain("<w:ins ");
  expect(bodyLines(file).find((l) => l.includes("Heron"))).toBe(row);
});
