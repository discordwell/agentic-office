// A sheet renamed to a name with an apostrophe in a file whose writer puts attributes in single quotes: the name is
// written for the quotes it stands in, so the file still opens and its link goes to the sheet.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { writeXlsx, XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { withPart } from "./testing/book-part.ts";
import { removeCopies, written } from "./testing/files.ts";
import { modelOf } from "@agentic-office/service/folder/xlsx";

afterEach(removeCopies);

it("writes a name with an apostrophe into an attribute in single quotes", async () => {
  const s = new XSheet("Shore");
  s.line(1, 1, [{ v: "Kelp" }, { v: 7 }]);
  const c = new XSheet("Contents");
  c.line(1, 1, [{ v: "Counts" }]);
  c.hyperlinks.push({ ref: "A1", display: "Counts", location: "Shore!A1" });
  const plain = writeXlsx({ title: "Shore", sheets: [s, c], names: [], date1904: false });
  const named = withPart(plain, "xl/workbook.xml", 'name="Shore"', "name='Shore'");
  const file = written("Shore.xlsx", withPart(named, "xl/worksheets/sheet2.xml", 'location="Shore!A1"', "location='Shore!A1'"));
  await runAo(["open", file], { PATH: "" });
  const book = join(`${file}.ao`, "book.md");
  writeFileSync(book, readFileSync(book, "utf8").replace("1. Shore", "1. Tide '31"));
  const r = await runAo(["save", file], { PATH: "" });
  expect(r.text).toContain("1 change written.");
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  expect(m.model.sheets.map((x) => x.name)).toEqual(["Tide '31", "Contents"]);
  expect(m.model.sheets[1]?.hyperlinks.map((h) => h.target)).toEqual(["'Tide ''31'!A1"]);
});
