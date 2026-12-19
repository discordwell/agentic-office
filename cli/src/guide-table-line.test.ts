// The guide shows a new table's own line: its look in [ ] on a ⟦table⟧ line above its rows, widths, the rows'
// height and the gutter between its columns among its words; and that line, written as the guide shows it, saves the
// table so.
import { readFileSync, rmSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, removeCopies, written } from "./testing/files.ts";
import { mainXml } from "./testing/word.ts";

afterEach(removeCopies);

const FORM = "[no lines · widths N pt, … · rows N mm · gutter N pt] ⟦table⟧";

describe("the guide's line for a new table", () => {
  it("shows the look line above a new table's rows, and the line saves as it shows", async () => {
    const file = written("Ponds.docx", new Uint8Array());
    rmSync(file);
    expect((await runAo(["new", file], {})).exit).toBe(0);
    const guide = readFileSync(join(`${file}.ao`, "README.md"), "utf8");
    const line = guide.split("\n").find((l) => l.startsWith("A row is | cell | cell |")) ?? "";
    expect(line).toContain(`Rows make a table, ${FORM} above;`);
    const typed = FORM.replace("N pt, …", "150 pt, 150 pt")
      .replace("N mm", "20 mm")
      .replace("gutter N pt", "gutter 24 pt");
    editBody(file, (ls) => [
      typed,
      "| Toad pond | Deep |",
      "| Fern bank | Shallow |",
      ...ls.filter((l) => l.includes("⟦end of the document⟧")),
    ]);
    const out = await runAo(["save", file], {});
    expect(out.text).not.toMatch(/Not saved|Not written/u);
    expect(out.exit).toBe(0);
    const table = /<w:tbl>[\s\S]*?<\/w:tbl>/u.exec(mainXml(file))?.[0] ?? "";
    expect(table).not.toMatch(/w:val="single"/u);
    expect([...table.matchAll(/<w:gridCol w:w="(\d+)"\/>/gu)].map((m) => m[1])).toEqual([
      "3000",
      "3000",
    ]);
    expect(table.match(/<w:trHeight w:val="1134" w:hRule="exact"\/>/gu)).toHaveLength(2);
    const margins = /<w:tblCellMar>[\s\S]*?<\/w:tblCellMar>/u.exec(table)?.[0] ?? "";
    expect(margins).toContain('<w:left w:w="240" w:type="dxa"/>');
    expect(margins).toContain('<w:right w:w="240" w:type="dxa"/>');
  });
});
