// A list of points written with its unit once, after the last, as "widths 150, 110, 121 pt" on a table's line or
// "tabs 72, 144 pt" on a paragraph's, reads as each with that unit; the folder shows each with its unit.
import { rmSync } from "node:fs";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies, written } from "./testing/files.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

/** The widths of the saved table's grid columns, in twips, a tracked change's old grid aside. */
const gridOf = (file: string): string[] =>
  [
    ...mainXml(file)
      .replace(/<w:tblGridChange\b[\s\S]*?<\/w:tblGridChange>/gu, "")
      .matchAll(/<w:gridCol w:w="(\d+)"\/>/gu),
  ].map((m) => m[1] ?? "");

/** A new file whose body is `lines`, unsaved. */
async function fresh(lines: readonly string[]): Promise<string> {
  const file = written("Groyne survey.docx", new Uint8Array());
  rmSync(file);
  expect((await runAo(["new", file], {})).exit).toBe(0);
  editBody(file, (ls) => [...lines, ...ls.filter((l) => l.includes("⟦end of"))]);
  return file;
}

it("a new table's widths with one unit after the last are each in that unit", async () => {
  const file = await fresh([
    "Groyne survey",
    "[widths 150, 110, 100, 121 pt] ⟦table⟧",
    "| Kelp | Shingle | Dune | Swell |",
    "| 4 | 7 | 2 | 9 |",
  ]);
  const saved = await runAo(["save", file], {});
  expect(saved.exit, saved.text).toBe(0);
  expect(gridOf(file)).toEqual(["3000", "2200", "2000", "2420"]);
  const line = bodyLines(file).find((l) => l.includes("⟦table")) ?? "";
  expect(line).toContain("widths 150 pt, 110 pt, 100 pt, 121 pt");
});

it("an old table's widths written with one unit after the last are each in that unit", async () => {
  const cell = (text: string, twips: number): string =>
    `<w:tc><w:tcPr><w:tcW w:w="${twips}" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>${text}</w:t></w:r></w:p></w:tc>`;
  const table = `<w:tbl><w:tblPr><w:tblW w:w="5000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="2000"/></w:tblGrid><w:tr>${cell("Kelp", 3000)}${cell("Dune", 2000)}</w:tr></w:tbl>`;
  const title = "<w:p><w:r><w:t>Groyne survey</w:t></w:r></w:p>";
  const file = wordFile("Groyne survey.docx", `${title}${table}<w:p/>`);
  await runAo(["open", file], {});
  editBody(file, (ls) => ls.map((l) => l.replace("widths 150 pt, 100 pt", "widths 150, 180 pt")));
  const saved = await runAo(["save", file], {});
  expect(saved.exit, saved.text).toBe(0);
  expect(gridOf(file)).toEqual(["3000", "3600"]);
});

it("tab stops with one unit after the last are each in that unit", async () => {
  const file = await fresh(["[tabs 72, 144 pt right] Kelp⇥Dune⇥Swell"]);
  const saved = await runAo(["save", file], {});
  expect(saved.exit, saved.text).toBe(0);
  expect(saved.text).not.toContain("look words you did not write");
  const tabs = [...mainXml(file).matchAll(/<w:tab w:val="(\w+)" w:pos="(\d+)"\/>/gu)].map(
    (m) => `${m[1]} ${m[2]}`,
  );
  expect(tabs).toEqual(["left 1440", "right 2880"]);
});
