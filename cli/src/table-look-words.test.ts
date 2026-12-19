// Every look word the guide gives a table's line is taken on a new table's line and on an old one, none read as a
// table style's name: no lines, widths, rows N mm, gutter, kept on one page, last rows kept, rows not split, cells
// N pt after, header row, no header row and fixed columns. A word a new table's line does not take is refused by name,
// with the line to write keeping the words it takes.
import { rmSync } from "node:fs";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, removeCopies, written } from "./testing/files.ts";
import { mainXml } from "./testing/word.ts";

afterEach(removeCopies);

const END = "⟦end of the document⟧";
const ROWS = ["| Teasel | Cardère |", "| Burdock | Bardane |"];
const WORDS = [
  "no lines",
  "widths 150 pt, 250 pt",
  "rows 20 mm",
  "gutter 24 pt",
  "kept on one page",
  "last rows kept",
  "rows not split",
  "cells 6 pt after",
  "header row",
  "no header row",
  "fixed columns",
];

async function saved(lines: readonly string[]) {
  const file = written("Quebb.docx", new Uint8Array());
  rmSync(file);
  expect((await runAo(["new", file], {})).exit).toBe(0);
  editBody(file, (ls) => [...lines, ...ls.filter((l) => l.includes(END))]);
  return { file, out: await runAo(["save", file], {}) };
}

const table = (file: string): string => /<w:tbl>[\s\S]*?<\/w:tbl>/u.exec(mainXml(file))?.[0] ?? "";

describe("a look word the guide gives a table's line", () => {
  for (const word of WORDS) {
    it(`is taken on a new table's line: ${word}`, async () => {
      const { out } = await saved([`[${word}] ⟦table⟧`, ...ROWS]);
      expect(out.text).not.toMatch(/Not saved|Not written|table style "/u);
      expect(out.exit).toBe(0);
      expect(out.text).toContain(`it took from its ⟦table⟧ line: ${word}`);
    });

    it(`is taken on an old table's line: ${word}`, async () => {
      const { file } = await saved(["Ponds.", ...ROWS]);
      const put = (l: string): string =>
        l.replace(/^(\{\w{6}\}) (\[[^\]]*\] )?⟦table/u, `$1 [${word}] $2⟦table`);
      editBody(file, (ls) => ls.map(put));
      const out = await runAo(["save", file], {});
      expect(out.text).not.toMatch(/Not saved|Not written|table style "/u);
      expect(out.exit).toBe(0);
    });
  }

  it("no lines on an old ruled table takes its lines off", async () => {
    const { file } = await saved(["Ponds.", ...ROWS]);
    expect(table(file)).toMatch(/w:val="single"/u);
    editBody(file, (ls) => ls.map((l) => l.replace(/^(\{\w{6}\}) \[/u, "$1 [no lines · ")));
    const out = await runAo(["save", file], {});
    expect(out.text).toMatch(/table set: no lines/u);
    expect(table(file)).not.toMatch(/w:val="single"/u);
  });

  it("cells 6 pt after on a new table's line spaces every cell's paragraph", async () => {
    const { file } = await saved(["[cells 6 pt after] ⟦table⟧", ...ROWS]);
    const paras = [...table(file).matchAll(/<w:p>[\s\S]*?<\/w:p>/gu)].map((m) => m[0]);
    expect(paras).toHaveLength(4);
    for (const p of paras) expect(p).toMatch(/<w:spacing [^>]*w:after="120"/u);
  });

  it("a word a new table's line does not take is refused by name, the line to write keeping its widths", async () => {
    const line = "[no lines · widths 150 pt, 250 pt · cells 4 pt before] ⟦table⟧";
    const { out } = await saved([line, ...ROWS]);
    expect(out.exit).toBe(1);
    expect(out.text).toContain("[cells 4 pt before] is not a word a table's line takes");
    expect(out.text).toContain("write instead: [no lines · widths 150 pt, 250 pt] ⟦table⟧");
  });
});
