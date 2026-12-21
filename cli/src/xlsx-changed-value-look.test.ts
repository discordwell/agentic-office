// A cell whose value alone a save changes keeps the look it has: a plain cell between bordered ones stays plain, and
// the receipt can say that the rest of the file is as it was. An empty cell filled in the same table takes the look of
// its column, as a row a person adds does.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { XSheet, type XStyle } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };
const HEAD: XStyle = { font: { bold: true }, fill: "E2EFDA", border: "thin" };
const BOX: XStyle = { border: "thin" };

/** Sheet "Skeins": a dye and who keeps it on rows 2 to 7, boxed but for row 4, which is plain, and B6, which is empty. */
function skeins(): XSheet {
  const s = new XSheet("Skeins");
  s.line(1, 1, [{ v: "Dye", s: HEAD }, { v: "Kept by", s: HEAD }, { v: "Skeins", s: HEAD }]);
  const rows = [["Madder", "Tansy"], ["Weld", "Comfrey"], ["Woad", "[Name]"], ["Lichen", "Teasel"], ["Walnut"], ["Oak gall", "Burdock"]];
  rows.forEach(([dye = "", holder], k) => {
    const look = k === 2 ? {} : { s: BOX };
    s.line(k + 2, 1, [{ v: dye, ...look }, holder === undefined ? null : { v: holder, ...look }, { v: 3 + k, ...look }]);
  });
  return s;
}

it("a changed value leaves its cell the look it has, and one typed in an empty cell takes its column's", async () => {
  const file = bookFile("Skeins.xlsx", [skeins()]);
  await runAo(["open", file], NO_RENDERER);
  const [path, looks] = [join(`${file}.ao`, "sheets", "Skeins.md"), join(`${file}.ao`, "format.md")];
  expect(readFileSync(looks, "utf8")).not.toMatch(/^[AB]4\b/mu);
  const change = async (from: string, to: string): Promise<string> => {
    const text = readFileSync(path, "utf8");
    expect(text).toContain(from);
    writeFileSync(path, text.replace(from, to));
    const saved = await runAo(["save", file], NO_RENDERER);
    expect(saved.exit).toBe(0);
    return saved.text;
  };
  const changed = await change("| Woad | [Name] |", "| Woad | Comfrey |");
  expect(readFileSync(path, "utf8")).toContain("| Woad | Comfrey |");
  expect(readFileSync(looks, "utf8")).not.toMatch(/^(?:A4:)?B4(?::C4)?: /mu);
  expect(readFileSync(looks, "utf8")).toMatch(/^A5:C5: border$/mu);
  expect(changed).toContain("Everything else in the file is as it was.");
  await change("| Walnut |  |", "| Walnut | Bistort |");
  expect(readFileSync(looks, "utf8")).toMatch(/^A5:C7: border$/mu);
});
