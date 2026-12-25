// ao check on a workbook whose name says another kind than the file: a save by a program writes the kind it read, and
// Excel opens none of these, as openpyxl's guide says. No Excel was asked.
import { writeXlsx, XSheet } from "@agentic-office/bench/generator/xlsx";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editedPart } from "./testing/book-part.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const PLAIN = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml";
const MACROS = "application/vnd.ms-excel.sheet.macroEnabled.main+xml";
const TEMPLATE = "application/vnd.openxmlformats-officedocument.spreadsheetml.template.main+xml";

function book(type: string, picked = 12): Uint8Array {
  const s = new XSheet("Orchard");
  s.line(1, 1, [{ v: "Tree" }, { v: "Baskets" }]);
  s.line(2, 1, [{ v: "Pear" }, { v: picked }]);
  const made = writeXlsx({ title: "Orchard", sheets: [s], names: [], date1904: false });
  return type === PLAIN ? made : editedPart(made, "[Content_Types].xml", (text) => text.replace(PLAIN, type));
}

async function linesOf(name: string, type: string, old?: readonly [name: string, type: string]): Promise<string[]> {
  const now = written(name, book(type));
  const was = old === undefined ? undefined : written(old[0], book(old[1], 11));
  const { text } = await runAo(["check", now, ...(was === undefined ? [] : ["--against", was])], { PATH: "" });
  return text.split("\n").filter((l) => l.includes("Excel does not open"));
}

it.each<[string, string, RegExp]>([
  ["Picked.xlsm", PLAIN, /its name ends in \.xlsm, and the file says that it is a workbook without macros\. Name it \.xlsx, as it holds no macros\.$/u],
  ["Picked.xlsx", MACROS, /its name ends in \.xlsx, and the file says that it is a workbook with macros\. Save it as a workbook without macros/u],
  ["Picked.xlsx", TEMPLATE, /its name ends in \.xlsx, and the file says that it is a template\. Save it as a workbook/u],
])("names %s that says it is %s, by itself and against the file it came from", async (name, type, line) => {
  expect(await linesOf(name, type)).toEqual([expect.stringMatching(line)]);
  expect(await linesOf(name, type, ["Before.xlsx", PLAIN])).toEqual([expect.stringMatching(line)]);
});

it("says nothing where name and file agree, nor of a file that was so before", async () => {
  expect(await linesOf("Picked.xlsx", PLAIN)).toEqual([]);
  expect(await linesOf("Picked.xlsm", MACROS)).toEqual([]);
  expect(await linesOf("Picked.xlsm", PLAIN, ["Before.xlsm", PLAIN])).toEqual([]);
});
