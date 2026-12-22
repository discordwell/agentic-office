// A new table whose cells hold a heading lays out the document's lines, in whatever row it stands and wherever the
// table goes: after a table of data it takes none of that table's look. It has no lines, no header row and equal
// columns, and the receipt says so and names the line that rules it. So does one whose first row holds list items or
// more than one paragraph a cell; under a row of labels those are data's, and the table is ruled as any other.
import { rmSync } from "node:fs";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, removeCopies, written } from "./testing/files.ts";
import { mainXml } from "./testing/word.ts";

afterEach(removeCopies);

const END = "[Letter portrait · margins 72 pt] ⟦end of the document⟧";

/** A new Word file of `lines`, saved directly. */
async function made(lines: readonly string[]): Promise<string> {
  const file = written("Newt notes.docx", new Uint8Array());
  rmSync(file);
  expect((await runAo(["new", file], {})).exit).toBe(0);
  editBody(file, () => [...lines, END]);
  expect((await runAo(["save", file], {})).exit).toBe(0);
  return file;
}

const tables = (file: string): string[] =>
  [...mainXml(file).matchAll(/<w:tbl>[\s\S]*?<\/w:tbl>/gu)].map((m) => m[0]);
const grid = (xml: string): number[] =>
  [...xml.matchAll(/<w:gridCol w:w="(\d+)"\/>/gu)].map((m) => Number(m[1]));

/** A layout table's look: Word's Normal Table, no borders, no header row, no shade, no bold, equal columns. */
function expectLayout(table: string): void {
  expect(table).toContain('<w:tblStyle w:val="TableNormal"/>');
  expect(table).not.toContain("<w:tblBorders>");
  expect(table).not.toContain("<w:tblHeader/>");
  expect(table).not.toContain("<w:shd ");
  expect(table).not.toMatch(/<w:b\/>/u);
  const [a = 0, b = 0] = grid(table);
  expect(Math.abs(a - b)).toBeLessThanOrEqual(1);
}

const SAID =
  /lays out lines of the document.*no header row, its columns equal \(on its line, \[Table Grid · header row\] makes it a ruled table with a header row\)/u;

describe("a new table of headings, lists or paragraphs lays them out", () => {
  for (const track of [false, true])
    it(`after a table of data, takes none of its look${track ? ", tracked" : ""}`, async () => {
      const file = await made([
        "[Title] Newt Notes",
        "# Where to look",
        "Take a lamp.",
        "| [shaded E8D9C4] **Time** | [shaded E8D9C4] **Place** |",
        "| Dusk | Toad pond |",
        "| Dawn | Fern bank |",
        "",
        "Our best time is dusk at the toad pond, where the tadpoles gather.",
        "# Sightings",
        "Tell the warden.",
      ]);
      editBody(file, (ls) => {
        const kept = ls.filter((l) => !/Our best time|Sightings|Tell the warden|⟦end of/u.test(l));
        return [
          ...kept,
          "",
          "| Our best time is dusk at the toad pond, where the tadpoles gather. | Venez au crépuscule. |",
          "| # Sightings | # Signalez |",
          "| Tell the warden. | Dites-le au gardien. |",
          END,
        ];
      });
      const out = await runAo(["save", file, ...(track ? ["--track"] : [])], {});
      expect(out.text).not.toMatch(/Not saved|Not written/u);
      expect(out.exit).toBe(0);
      const [data, layout] = tables(file);
      expect(data).toContain("<w:tblHeader/>");
      expect(layout).toMatch(/Sightings/u);
      expectLayout(layout ?? "");
      expect(out.text).toMatch(SAID);
      expect(out.text).not.toMatch(/as in table \{/u);
    });

  it.each([
    ["two paragraphs", "| Deep ¶ Cold all year | Muddy |"],
    ["a list item", "| - a net | - a lamp |"],
  ])("lays out a table whose first row holds %s a cell", async (_what, first) => {
    const file = await made(["Ponds.", first, "| Toad pond | Fern bank |"]);
    const [table] = tables(file);
    expectLayout(table ?? "");
  });

  it.each([
    ["one plain paragraph", "Deep"],
    ["two paragraphs", "Deep ¶ Cold all year"],
    ["a list item", "- a net"],
  ])("keeps a table of labels over a cell of %s a table of data", async (_what, cell) => {
    const file = await made(["Ponds.", "| Pond | Water |", `| Toad pond | ${cell} |`]);
    const [table] = tables(file);
    expect(table).toContain("<w:tblHeader/>");
    expect(table).toContain("<w:tblBorders>");
  });
});
