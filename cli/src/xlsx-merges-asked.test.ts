// Cells merged into one, or parted again, as a workbook's folder is asked: `merge A1:D1` in a sheet's file, a range on its
// `# merged:` line, that line taken out, or `merged and centered` as a look in format.md. A merge keeps its first cell
// alone, so one over other cells that hold something is not made, with those cells named. Read from the saved file.
import { appendFileSync, readFileSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { DEFAULT_LIMITS, openPackage, partXml } from "@agentic-office/service/core";
import type { PartName } from "@agentic-office/types";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { modelOf } from "@agentic-office/service/folder/xlsx";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };
const path = (file: string, name: string): string => join(`${file}.ao`, name);
const SHEET = "sheets/Sheet1.md";
const save = (file: string) => runAo(["save", file], NO_RENDERER);
const ROWS = "A1: Barley by field\nA3: Field | Sown | Bushels\nA4: Upper | 4 | 120\nA5: Lower | 6 | 210\n";

/** A new workbook with `text` as its sheet's file and `looks` under the sheet's heading of format.md, saved. */
async function typed(text: string, looks = "") {
  const file = join(dirname(written("seed.txt", new Uint8Array())), "Barley.xlsx");
  await runAo(["new", file], NO_RENDERER);
  writeFileSync(path(file, SHEET), text);
  if (looks !== "") appendFileSync(path(file, "format.md"), `\n## Sheet1\n${looks}\n`);
  return { file, ...(await save(file)) };
}
function edit(file: string, name: string, from: string | RegExp, to: string): void {
  const text = readFileSync(path(file, name), "utf8");
  expect(text).toMatch(from);
  writeFileSync(path(file, name), text.replace(from, () => to));
}

/** The sheet part's text, and what the first cell's look is aligned to. */
function sheet(file: string): { readonly xml: string; readonly align: string | null } {
  const bytes = new Uint8Array(readFileSync(file));
  const [opened, book] = [openPackage(bytes, DEFAULT_LIMITS, ["spreadsheet"]), modelOf(bytes)];
  if (!opened.ok || typeof book === "string") throw new Error("the workbook does not open");
  const s = book.model.sheets[0];
  const part = partXml(opened.doc, (s?.part ?? "") as PartName);
  const first = s?.cells.get(1, 1);
  return {
    xml: part?.ok === true ? part.xml.text : "",
    align: first === undefined ? null : (book.model.styles.classOf(first.xf)?.align?.horizontal ?? null),
  };
}
const merges = (file: string): string[] => [...sheet(file).xml.matchAll(/<mergeCell ref="([^"]*)"\/>/gu)].map((m) => m[1] ?? "");

describe("cells merged", () => {
  it("by a line of the sheet's file, whole and in the order the format asks, and shown on the sheet's line", async () => {
    const { file, exit, text } = await typed(`${ROWS}merge A1:C1\nfilter A3:C5\n`);
    expect(exit, text).toBe(0);
    expect(sheet(file).xml).toMatch(/<\/sheetData><autoFilter ref="A3:C5"\/><mergeCells count="1"><mergeCell ref="A1:C1"\/><\/mergeCells>/u);
    expect(readFileSync(path(file, SHEET), "utf8")).toContain("# merged: A1:C1\n");
    expect(text).toContain("Sheet1!A1:C1 is one merged cell");
  });

  it("and centered by a look line, in either file", async () => {
    for (const [body, looks] of [[ROWS, "A1:C1: merged and centered · bold"], [`${ROWS}A1:C1: merge & center\n`, ""], [`${ROWS}merge and center A1:C1\n`, ""]] as const) {
      const { file, exit, text } = await typed(body, looks);
      expect(exit, text).toBe(0);
      expect(merges(file)).toEqual(["A1:C1"]);
      expect(sheet(file).align).toBe("center");
    }
  });

  it("more or fewer by the ranges of the sheet's line, and none once it is taken out", async () => {
    const { file } = await typed(`${ROWS}A7: Notes\nmerge A1:C1, A7:C8\n`);
    expect(merges(file)).toEqual(["A1:C1", "A7:C8"]);
    edit(file, SHEET, "# merged: A1:C1, A7:C8", "# merged: A1:C1, A9:B9");
    expect((await save(file)).exit).toBe(0);
    expect(merges(file)).toEqual(["A1:C1", "A9:B9"]);
    edit(file, SHEET, "# merged: A1:C1, A9:B9\n", "unmerge A9:B9\n# merged: A1:C1, A9:B9\n");
    expect((await save(file)).exit).toBe(0);
    expect(merges(file)).toEqual(["A1:C1"]);
    edit(file, SHEET, "# merged: A1:C1\n", "");
    const out = await save(file);
    expect(out.exit, out.text).toBe(0);
    expect(sheet(file).xml).not.toContain("mergeCell");
    expect(out.text).toContain("the merged cells Sheet1!A1:C1 are parted");
  });

  it("parted by a line, the cells given what the same save types in them", async () => {
    const { file } = await typed(`${ROWS}merge A1:C1\n`);
    edit(file, SHEET, "# merged: A1:C1\n", "");
    appendFileSync(path(file, SHEET), "C1: 2031\n");
    const out = await save(file);
    expect(out.exit, out.text).toBe(0);
    expect(merges(file)).toEqual([]);
    expect(readFileSync(path(file, SHEET), "utf8")).toMatch(/^C1: 2031$/mu);
  });

  it("never over cells that hold something, those of the same save too, unless it empties them", async () => {
    const { file, exit, text } = await typed(`${ROWS}merge A4:C4\nmerge A1:C1\n`);
    expect(exit, text).not.toBe(0);
    expect(text).toMatch(/A4:C4 would keep only what its first cell holds and lose what is in B4 and C4/u);
    expect(merges(file)).toEqual(["A1:C1"]);
    edit(file, SHEET, "B5: 6\nC5: 210", "B5: \nC5: \nmerge A5:C5");
    const out = await save(file);
    expect(out.exit, out.text).toBe(0);
    expect(merges(file)).toEqual(["A1:C1", "A5:C5"]);
  });

  it("not where they cut another merge or a table's cells", async () => {
    const { file } = await typed(`${ROWS}merge A1:C1\n`, "A3:C5: table Fields");
    expect(merges(file)).toEqual(["A1:C1"]);
    appendFileSync(path(file, SHEET), "merge C1:D1\nmerge A5:A6\n");
    const out = await save(file);
    expect(out.text).toContain("C1:D1 cuts the merged cells A1:C1 in two");
    expect(out.text).toContain("A5:A6 is in the table Fields on A3:C5");
    expect(merges(file)).toEqual(["A1:C1"]);
  });
});
