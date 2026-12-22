// The [ ] of a new table's ⟦table⟧ line takes the looks people name in words of their own: lines, a grid or borders are
// lines, no borders is no lines, and a header's shade goes in its header row's cells. A word it does not know holds
// back that word alone: the table is written with the rest of its look, and the receipt names the word.
import { rmSync } from "node:fs";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies, written } from "./testing/files.ts";
import { mainXml } from "./testing/word.ts";

afterEach(removeCopies);

const ROWS = ["| Kiln | Pots |", "| Upper | 14 |", "| Lower | 9 |"];

/** A new file whose body is a line, a table under `head` and a line, saved. */
async function kilns(head: string) {
  const file = written("Kiln log.docx", new Uint8Array());
  rmSync(file);
  expect((await runAo(["new", file], {})).exit).toBe(0);
  editBody(file, (ls) => [
    `${(ls[0] ?? "").trim()} Fired in May.`,
    `${head} ⟦table⟧`,
    ...ROWS,
    "Glazed by hand.",
    ...ls.filter((l) => l.includes("⟦end of")),
  ]);
  const out = await runAo(["save", file], {});
  const table = /<w:tbl>[\s\S]*?<\/w:tbl>/u.exec(mainXml(file))?.[0] ?? "";
  return { file, out, table };
}

const widths = (table: string): number[] =>
  [...table.matchAll(/<w:gridCol w:w="(\d+)"\/>/gu)].map((m) => Number(m[1]));

describe("a new table's line", () => {
  for (const word of ["lines", "grid", "borders", "all borders", "gridlines"])
    it(`[${word}] is a table with its lines`, async () => {
      const { out, table } = await kilns(`[header row · ${word} · widths 160 pt, 60 pt]`);
      expect(out.exit, out.text).toBe(0);
      expect(table).toMatch(/w:val="single"/u);
      expect(table).toContain("<w:tblHeader/>");
      expect(widths(table)).toEqual([3200, 1200]);
      expect(out.text).not.toMatch(/Not written|, without /u);
    });

  for (const word of ["no borders", "borderless", "no grid"])
    it(`[${word}] is a table with none`, async () => {
      const { out, table } = await kilns(`[${word}]`);
      expect(out.exit, out.text).toBe(0);
      expect(table).toContain(">Upper</w:t>");
      expect(table).not.toMatch(/w:val="single"/u);
    });

  it("puts a header's shade in the cells of its header row and no other", async () => {
    const { out, table } = await kilns("[widths 160 pt, 60 pt · header shaded E8EEDC]");
    expect(out.exit, out.text).toBe(0);
    expect(table.match(/<w:shd [^>]*w:fill="E8EEDC"\/>/gu)).toHaveLength(2);
    expect(table.split("</w:tr>")[0]?.match(/w:fill="E8EEDC"/gu)).toHaveLength(2);
    expect(table).not.toContain('w:fill="D9D9D9"');
  });

  for (const [what, word] of [
    ["a word it does not know", "sparkling"],
    ["the name of a table style the document has not got", "Potter's Grid 7"],
    ["widths of more columns than it has", "widths 90 pt, 70 pt, 60 pt"],
  ] as const)
    it(`${what} is left out and named, and the table and the text round it are written`, async () => {
      const { file, out, table } = await kilns(`[no lines · ${word}]`);
      expect(out.exit, out.text).toBe(0);
      expect(table).toContain(">Upper</w:t>");
      expect(table).not.toMatch(/w:val="single"/u);
      expect(bodyLines(file).join("\n")).toContain("Glazed by hand.");
      expect(out.text).toContain(`, without "${word}" (`);
    });
});

it("[lines] on the line of a table without lines draws them", async () => {
  const { file, table } = await kilns("[no lines]");
  expect(table).not.toMatch(/w:val="single"/u);
  editBody(file, (ls) => ls.map((l) => l.replace("no lines", "lines")));
  const out = await runAo(["save", file], {});
  expect(out.exit, out.text).toBe(0);
  expect(mainXml(file)).toMatch(/<w:tbl>[\s\S]*w:val="single"[\s\S]*<\/w:tbl>/u);
});
