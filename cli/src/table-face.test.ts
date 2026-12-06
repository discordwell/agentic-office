// A table line's font words are a reading of its cells' own, never a setting: a line that leaves them out beside
// new widths is written, and one that changes only them writes nothing, and neither is held.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies } from "./testing/files.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

/** Arial at 9 pt, set on each cell's run. */
const ARIAL = '<w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:sz w:val="18"/></w:rPr>';
const para = (t: string): string => `<w:p><w:r><w:t>${t}</w:t></w:r></w:p>`;
const cell = (t: string): string => `<w:tc><w:p><w:r>${ARIAL}<w:t>${t}</w:t></w:r></w:p></w:tc>`;
/** A table of a 2000 and a 4000 twip column, 100 pt and 200 pt. */
const table = (a: string, b: string): string =>
  `<w:tbl><w:tblPr><w:tblW w:w="6000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="4000"/></w:tblGrid><w:tr>${cell(a)}${cell(b)}</w:tr></w:tbl>`;
const BODY = `${para("Fees.")}${table("Item", "Terms")}${para("Hours.")}${table("Desk", "Open")}${para("End.")}`;

const tableLines = (file: string): string[] => bodyLines(file).filter((l) => l.includes("⟦table"));
const gridOf = (file: string): string[] =>
  [
    ...mainXml(file)
      .replace(/<w:tblGridChange\b[\s\S]*?<\/w:tblGridChange>/gu, "")
      .matchAll(/<w:gridCol w:w="(\d+)"\/>/gu),
  ].map((m) => m[1] ?? "");
/** The size each cell's run is set to, in half points. */
const cellSizes = (file: string): string[] =>
  [...mainXml(file).matchAll(/<w:tc>[\s\S]*?<w:sz w:val="(\d+)"\/>/gu)].map((m) => m[1] ?? "");
const notesOn = (text: string): string[] =>
  text.split("\n").filter((l) => l.includes("fonts change on the cells' words"));

describe("a table line's font words", () => {
  it("left out beside new widths: the widths are written, the cells keep their font, and one line says where fonts change", async () => {
    const file = wordFile("Terms.docx", BODY);
    await runAo(["open", file], {});
    expect(tableLines(file).every((l) => l.includes("Arial 9 pt"))).toBe(true);
    editBody(file, (ls) =>
      ls.map((l) =>
        l.includes("⟦table") ? l.replace(/\[widths [^\]]*\]/u, "[widths 150 pt, 150 pt]") : l,
      ),
    );
    const saved = await runAo(["save", file], {});
    expect({ exit: saved.exit, text: saved.text }).toMatchObject({ exit: 0 });
    expect(saved.text).not.toContain("Not written");
    expect(gridOf(file)).toEqual(["3000", "3000", "3000", "3000"]);
    expect(cellSizes(file)).toEqual(["18", "18", "18", "18"]);
    const notes = notesOn(saved.text);
    expect(notes).toHaveLength(1);
    expect(notes[0]?.match(/line \d+/gu)).toHaveLength(2);
    expect(tableLines(file).every((l) => l.includes("Arial 9 pt"))).toBe(true);
  });

  it("changed alone: nothing is held or written, and the save says where fonts change", async () => {
    const file = wordFile("Terms.docx", BODY);
    await runAo(["open", file], {});
    editBody(file, (ls) =>
      ls.map((l, k) =>
        k === ls.findIndex((x) => x.includes("⟦table"))
          ? l.replace("Arial 9 pt", "Arial 12 pt")
          : l,
      ),
    );
    const saved = await runAo(["save", file], {});
    expect({ exit: saved.exit, text: saved.text }).toMatchObject({ exit: 0 });
    expect(saved.text).not.toContain("Not written");
    expect(cellSizes(file)).toEqual(["18", "18", "18", "18"]);
    expect(notesOn(saved.text)).toHaveLength(1);
  });
});
