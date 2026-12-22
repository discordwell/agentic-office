// Filter buttons put on a range of a sheet that has none, by the sheet's own line for them, by a line that asks for a
// filter in other words, or by a look line's word; the workbook then holds the hidden name Excel gives a filter's range.
import { appendFileSync, readFileSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { DEFAULT_LIMITS, openPackage, partXml } from "@agentic-office/service/core";
import type { PartName } from "@agentic-office/types";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };
const ROWS = "1 | Field | Sown | Bushels\n2 | Upper | 4 | 120\n3 | Lower | 6 | 210\n";
const sheetFile = (file: string): string => join(`${file}.ao`, "sheets/Sheet1.md");

async function typed(text: string, looks = "") {
  const file = join(dirname(written("seed.txt", new Uint8Array())), "Barley.xlsx");
  await runAo(["new", file], NO_RENDERER);
  writeFileSync(sheetFile(file), text);
  if (looks !== "") appendFileSync(join(`${file}.ao`, "format.md"), `\n## Sheet1\n${looks}\n`);
  return { file, ...(await runAo(["save", file], NO_RENDERER)) };
}
function part(file: string, name: string): string {
  const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["spreadsheet"]);
  if (!opened.ok) throw new Error("the workbook does not open");
  const read = partXml(opened.doc, name as PartName);
  return read?.ok === true ? read.xml.text : "";
}
const NAME = /<definedName name="_xlnm\._FilterDatabase" localSheetId="0" hidden="1">([^<]*)<\/definedName>/u;

it.each([
  ["# filter buttons on A1:C3", ""],
  ["filter A1:C3", ""],
  ["add filter buttons to A1:C3", ""],
  ["", "A1:C3: filter"],
])("puts them on by %s%s", async (line, looks) => {
  const { file, exit, text } = await typed(`${ROWS}${line}\n`, looks);
  expect(exit, text).toBe(0);
  expect(part(file, "/xl/worksheets/sheet1.xml")).toMatch(/<\/sheetData><autoFilter ref="A1:C3"\/>/u);
  expect(NAME.exec(part(file, "/xl/workbook.xml"))?.[1]).toBe("Sheet1!$A$1:$C$3");
  expect(readFileSync(sheetFile(file), "utf8")).toContain("# filter buttons on A1:C3\n");
  expect(text).toContain("Sheet1!A1:C3 has filter buttons on its first row");
});

it("moves those the sheet has, and takes them off with their name", async () => {
  const { file } = await typed(`${ROWS}filter A1:C2\n`);
  appendFileSync(sheetFile(file), "filter A1:C3\n");
  const moved = await runAo(["save", file], NO_RENDERER);
  expect(moved.exit, moved.text).toBe(0);
  expect(part(file, "/xl/worksheets/sheet1.xml").match(/<autoFilter[^>]*>/gu)).toEqual(['<autoFilter ref="A1:C3"/>']);
  expect(NAME.exec(part(file, "/xl/workbook.xml"))?.[1]).toBe("Sheet1!$A$1:$C$3");
  writeFileSync(sheetFile(file), readFileSync(sheetFile(file), "utf8").replace("# filter buttons on A1:C3\n", ""));
  const off = await runAo(["save", file], NO_RENDERER);
  expect(off.exit, off.text).toBe(0);
  expect(part(file, "/xl/worksheets/sheet1.xml")).not.toContain("autoFilter");
  expect(part(file, "/xl/workbook.xml")).not.toContain("_FilterDatabase");
});

it("leaves a table the buttons it has of its own", async () => {
  const { file, exit, text } = await typed(`${ROWS}filter A1:C3\n`, "A1:C3: table Fields");
  expect(text).toMatch(/table Fields/u);
  expect(part(file, "/xl/worksheets/sheet1.xml"), `${exit}`).not.toContain("<autoFilter");
});
