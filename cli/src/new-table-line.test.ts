// A ⟦table⟧ line written with no anchor directly above new rows is that new table's own line: the save takes its look
// in the save that makes the table, in the words an old table's line shows (a table style's name, widths, fixed
// columns, header row or no header row) and no lines, ignores a count it carries, and the receipt says what it took.
// A word it does not take is refused with the words it takes; a ⟦table⟧ line with no rows under it, with where they go.
import { rmSync } from "node:fs";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies, written } from "./testing/files.ts";
import { mainXml } from "./testing/word.ts";

afterEach(removeCopies);

/** A new Word file whose body.md holds `lines` above its end line, saved; the save's answer. */
async function savedNew(lines: readonly string[], track: boolean) {
  const file = written("Market stalls.docx", new Uint8Array());
  rmSync(file);
  expect((await runAo(["new", file], {})).exit).toBe(0);
  editBody(file, (ls) => [...lines, ...ls.filter((l) => l.includes("⟦end of the document⟧"))]);
  const out = await runAo(["save", file, ...(track ? ["--track"] : [])], {});
  return { file, out };
}

/** The document's first table, which each test here expects the save to have made. */
function table(file: string): string {
  const xml = /<w:tbl>[\s\S]*?<\/w:tbl>/u.exec(mainXml(file))?.[0];
  expect(xml, "the document's table").toBeDefined();
  return xml ?? "";
}
const ROWS = ["| Stall | Keeper |", "| Cheese | Odo Pelt |"];

describe("a new table's own line above its new rows", () => {
  for (const track of [false, true]) {
    const how = track ? ", tracked" : "";
    it(`[no lines · no header row] gives it no borders and no shaded first row${how}`, async () => {
      const lines = ["Stalls.", "[no lines · no header row] ⟦table⟧", ...ROWS];
      const { file, out } = await savedNew(lines, track);
      expect(out.text).not.toMatch(/Not saved/u);
      expect(out.exit).toBe(0);
      const xml = table(file);
      expect(xml.match(/<w:tr\b/gu)?.length).toBe(2);
      expect(xml).not.toMatch(/w:val="single"/u);
      expect(xml).not.toMatch(/<w:shd\b/u);
      expect(xml).not.toMatch(/<w:tblHeader\/>/u);
      expect(out.text).toMatch(/it took from its ⟦table⟧ line: no lines · no header row/u);
      const rows = bodyLines(file).filter((l) => /^\{\w{6}\} \|/u.test(l));
      expect(rows.map((l) => l.slice(9))).toEqual(ROWS);
    });

    it(`with no line above, the new table keeps its lines and its shaded header row${how}`, async () => {
      const { file, out } = await savedNew(["Stalls.", ...ROWS], track);
      expect(out.exit).toBe(0);
      const xml = table(file);
      expect(xml).toMatch(/w:val="single"/u);
      expect(xml).toMatch(/<w:shd\b[^>]*w:fill="D9D9D9"/u);
      expect(xml).toMatch(/<w:tblHeader\/>/u);
    });
  }

  it("takes widths and fixed columns, ignoring the count, above a side-by-side translation first in the file", async () => {
    const { file, out } = await savedNew(
      [
        "[fixed columns · widths 234 pt, 234 pt] ⟦table · 2 columns⟧",
        "| [Title] Fair guide | [Title] Guía de la feria |",
        "| # Hours | # Horas |",
        "| Bring a bag. | Lleve una bolsa. |",
      ],
      false,
    );
    expect(out.text).not.toMatch(/Not saved|cannot add one/u);
    expect(out.exit).toBe(0);
    const xml = table(file);
    expect(xml).toMatch(/<w:tblLayout w:type="fixed"\/>/u);
    const grid = [...xml.matchAll(/<w:gridCol w:w="(\d+)"\/>/gu)].map((m) => m[1]);
    expect(grid).toEqual(["4680", "4680"]);
    expect(out.text).toContain("it took from its ⟦table⟧ line: fixed columns · widths 234 pt, 234 pt");
    expect(bodyLines(file)[0]).toMatch(
      /^\{\w{6}\} \[rows not split · fixed columns · widths 234 pt, 234 pt\] ⟦table · 3 rows × 2 columns/u,
    );
  });

  it("names a table style the document has, as [Table Grid]", async () => {
    const { file, out } = await savedNew(["Stalls.", "[Table Grid] ⟦table⟧", ...ROWS], false);
    expect(out.exit).toBe(0);
    expect(table(file)).toMatch(/<w:tblStyle w:val="TableGrid"\/>/u);
  });

  it("refuses a table style the document lacks, naming the other words a table's line takes", async () => {
    const { out } = await savedNew(["Stalls.", "[Quillet Grid] ⟦table⟧", ...ROWS], false);
    expect(out.exit).toBe(1);
    expect(out.text).toContain(
      "the other words a table's line takes are its look: widths N pt, N pt · fixed columns · no lines · header row · no header row · kept on one page · last rows kept · rows not split · cells N pt after · cells keep with next · rows 143.5 mm · gutter 24 pt, joined by",
    );
  });

  it("refuses a word it does not take, naming the words it takes", async () => {
    const { out } = await savedNew(["Stalls.", "[cells centered · no lines] ⟦table⟧", ...ROWS], false);
    expect(out.exit).toBe(1);
    expect(out.text).toContain(
      "[cells centered] is not a word a table's line takes: a new table's line takes a table style's name, as [Table Grid], its words' look, as Cambria 10 pt · colour 1F3864, and widths N pt, N pt · fixed columns · no lines · header row · no header row · kept on one page",
    );
    expect(out.text).toMatch(/write instead: \[no lines\] ⟦table⟧/u);
  });

  it("refuses a ⟦table⟧ typed after words, saying it goes alone on its line above its rows", async () => {
    const { out } = await savedNew(["Stalls. ⟦table · 2 columns⟧", ...ROWS], false);
    expect(out.exit).toBe(1);
    expect(out.text).toMatch(/write a new table's ⟦table⟧ line alone on its line, with its rows under it/u);
    expect(out.text).not.toMatch(/cannot add one/u);
  });

  it("refuses a ⟦table⟧ line with no rows under it, saying to write them there", async () => {
    const { out } = await savedNew(["Stalls.", "⟦table · 2 columns⟧", "Open at nine."], false);
    expect(out.exit).toBe(1);
    expect(out.text).toMatch(/is a new table's line: write its rows under it/u);
    expect(out.text).not.toMatch(/cannot add one/u);
  });
});
