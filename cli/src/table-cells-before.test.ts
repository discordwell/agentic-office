// A table whose every cell paragraph has space before shows it on its ⟦table⟧ line, as it shows their space after, and
// a new table's line takes it: a table copied by its line and rows is written with the space before and after its line
// shows, where the copy lost the space before.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies } from "./testing/files.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const para = (text: string): string => `<w:p><w:r><w:t>${text}</w:t></w:r></w:p>`;
const cell = (text: string, width: number): string =>
  `<w:tc><w:tcPr><w:tcW w:w="${width}" w:type="dxa"/></w:tcPr><w:p><w:pPr><w:spacing w:before="40" w:after="40"/></w:pPr><w:r><w:t>${text}</w:t></w:r></w:p></w:tc>`;
const ROWS = [
  ["Wicks", "Corks"],
  ["14", "9"],
  ["12", "11"],
];
const TABLE =
  '<w:tbl><w:tblPr><w:tblStyle w:val="TableGrid"/><w:tblW w:w="5000" w:type="dxa"/><w:tblLayout w:type="fixed"/></w:tblPr>' +
  '<w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="2000"/></w:tblGrid>' +
  ROWS.map(([a, b]) => `<w:tr>${cell(a ?? "", 3000)}${cell(b ?? "", 2000)}</w:tr>`).join("") +
  "</w:tbl>";

/** Each table's cell paragraphs' w:spacing, table by table. */
const spacings = (file: string): string[][] =>
  [...mainXml(file).matchAll(/<w:tbl>[\s\S]*?<\/w:tbl>/gu)].map((t) =>
    [...t[0].matchAll(/<w:p\b[\s\S]*?<\/w:p>/gu)].map(
      (p) => /<w:spacing [^>]*\/>/u.exec(p[0])?.[0] ?? "",
    ),
  );

const LINE = /^\{\w{6}\} (\[[^\]]*\] ⟦table[^⟧]*⟧)/u;

describe("a table whose cells have space before", () => {
  it("shows it on its line, and a copy of the line and rows keeps it", async () => {
    const file = wordFile(
      "Quillet store.docx",
      [para("Tallied on the first."), TABLE, para("Tallied again on the tenth.")].join(""),
    );
    expect((await runAo(["open", file], {})).exit).toBe(0);
    const lines = bodyLines(file);
    const shown = lines.flatMap((l) => LINE.exec(l)?.[1] ?? []);
    expect(shown).toHaveLength(1);
    const line = shown[0] ?? "";
    expect(line).toContain("cells 2 pt before");
    expect(line).toContain("cells 2 pt after");
    const rows = lines.filter((l) => /^\{\w{6}\} \|/u.test(l)).map((l) => l.slice(9));
    expect(rows).toHaveLength(3);
    editBody(file, (ls) => {
      const at = ls.findIndex((l) => l.includes("Tallied again on the tenth."));
      return [...ls.slice(0, at + 1), line, ...rows, ...ls.slice(at + 1)];
    });
    const out = await runAo(["save", file], {});
    expect(out.text).not.toMatch(/Not saved|not a word a table's line takes/u);
    expect(out.exit).toBe(0);
    const [old, copy] = spacings(file);
    expect(copy).toEqual(old);
    expect(new Set(copy)).toEqual(new Set(['<w:spacing w:before="40" w:after="40"/>']));
  });
});
