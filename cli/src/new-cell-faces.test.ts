// Words' own look, as [words]{Arial 40 pt} or [words]{colour FF0000}, in a cell paragraph a save
// makes is written as an old cell's is: in a new table's cells, in a new row of an old table and in
// a new paragraph of an old cell, directly and tracked.
import { rmSync } from "node:fs";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, inserted, removeCopies, written } from "./testing/files.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

/** The run properties of the run whose text is `words`. */
function runProps(file: string, words: string): string {
  const run = new RegExp(`<w:r>(?:(?!</w:r>).)*<w:t[^>]*>${words}</w:t></w:r>`, "u");
  const found = run.exec(mainXml(file))?.[0] ?? "";
  return /<w:rPr>(.*?)<\/w:rPr>/u.exec(found)?.[1] ?? "";
}

const p = (t: string): string => `<w:p><w:r><w:t xml:space="preserve">${t}</w:t></w:r></w:p>`;
const cell = (...ps: string[]): string =>
  `<w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>${ps.map(p).join("")}</w:tc>`;
const SHED =
  p("Shed.") +
  '<w:tbl><w:tblPr><w:tblStyle w:val="TableGrid"/><w:tblW w:w="8000" w:type="dxa"/></w:tblPr>' +
  '<w:tblGrid><w:gridCol w:w="4000"/><w:gridCol w:w="4000"/></w:tblGrid>' +
  `<w:tr>${cell("Crate", "Class rope")}${cell("Shelf")}</w:tr></w:tbl>` +
  p("End.");

async function saved(file: string, track: boolean): Promise<void> {
  const out = await runAo(["save", file, ...(track ? ["--track"] : [])], {});
  expect(out.text).not.toMatch(/Not saved/u);
  expect(out.exit).toBe(0);
}

async function opened(track: boolean): Promise<string> {
  const file = wordFile("Shed.docx", SHED);
  expect((await runAo(["open", file, ...(track ? ["--track"] : [])], {})).exit).toBe(0);
  return file;
}

describe("words' own look in a cell paragraph a save makes", () => {
  for (const track of [false, true]) {
    const how = track ? ", tracked" : "";
    it(`is written in a new table's cells${how}`, async () => {
      const file = written("Crates.docx", new Uint8Array());
      rmSync(file);
      expect((await runAo(["new", file], {})).exit).toBe(0);
      editBody(file, (ls) => [
        "Top.",
        "| Crate ¶ [**Box 1**]{Arial 40 pt} ¶ [Class nets]{colour FF0000} |",
        ...ls.filter((l) => l.includes("⟦end of the document⟧")),
      ]);
      await saved(file, track);
      const box = runProps(file, "Box 1");
      expect(box).toMatch(/<w:rFonts w:ascii="Arial"/u);
      expect(box).toMatch(/<w:b\/>/u);
      expect(box).toMatch(/<w:sz w:val="80"\/>/u);
      expect(runProps(file, "Class nets")).toMatch(/<w:color w:val="FF0000"\/>/u);
      expect(runProps(file, "Crate")).toBe("");
    });

    it(`is written in a new row of an old table, and read back as written${how}`, async () => {
      const file = await opened(track);
      editBody(file, inserted("Shelf |", "| Crate ¶ [Box 3]{colour FF0000} | Loft |"));
      await saved(file, track);
      expect(runProps(file, "Box 3")).toMatch(/<w:color w:val="FF0000"\/>/u);
      const row = /\| Crate ¶ \{\w{6}\} \[Box 3\]\{colour FF0000\} \| Loft \|$/u;
      expect(bodyLines(file).some((l) => row.test(l))).toBe(true);
    });

    it(`is written in a new paragraph of an old cell, and read back as written${how}`, async () => {
      const file = await opened(track);
      editBody(file, (ls) =>
        ls.map((l) => l.replace("Class rope |", "Class rope ¶ [Class tins]{Arial 20 pt} |")),
      );
      await saved(file, track);
      const tins = runProps(file, "Class tins");
      expect(tins).toMatch(/<w:rFonts w:ascii="Arial"[^>]*\/><w:sz w:val="40"\/>/u);
      expect(bodyLines(file).some((l) => l.includes("[Class tins]{Arial 20 pt} |"))).toBe(true);
    });
  }
});
