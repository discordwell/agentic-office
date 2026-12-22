// A function added after Excel 2007 is stored under the name [MS-XLSX] 2.2.3 lists for it: most with the prefix
// _xlfn., four of them bare, as Excel reads those four under no other name. Each formula is read from the saved file.
import { DEFAULT_LIMITS, openPackage, partXml } from "@agentic-office/service/core";
import { appendFileSync, readFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { writeXlsx, XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

/** Sheet "Ferry": the day a crossing opens, the day it closes, and a toll. */
function ferry(): Uint8Array {
  const s = new XSheet("Ferry");
  const day = { numFmt: "yyyy-mm-dd" };
  s.line(1, 1, [{ v: "opens" }, { v: "closes" }, { v: "toll" }]);
  s.line(2, 1, [{ v: 46083, s: day }, { v: 46118, s: day }, { v: 4.3 }]);
  return writeXlsx({ title: "Ferry", sheets: [s], names: [], date1904: false });
}

/** A cell's formula and value as the file's markup has them. */
function held(file: string, at: string): string {
  const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["spreadsheet"]);
  if (!opened.ok) throw new Error(opened.refusal.detail);
  const read = partXml(opened.doc, "/xl/worksheets/sheet1.xml");
  const sheet = read?.ok === true ? read.xml.text : "";
  const cell = new RegExp(`<c r="${at}"[^>]*><f>([^<]*)</f><v>([^<]*)</v>`, "u").exec(sheet);
  return cell === null ? "" : `${cell[1] ?? ""} = ${cell[2] ?? ""}`;
}

it("stores each under its own name, with its value", async () => {
  const file = written("Ferry.xlsx", ferry());
  await runAo(["open", file], { PATH: "" });
  const lines = [
    "E2: =NETWORKDAYS.INTL(A2,B2)",
    "E3: =WORKDAY.INTL(A2,5)-A2",
    "E4: =ISO.CEILING(C2,2)",
    "E5: =ECMA.CEILING(C2,2)",
    "E6: =CEILING.PRECISE(C2,2)",
    "E7: =CEILING.MATH(C2,2)",
    "E8: =_xlfn.NETWORKDAYS.INTL(A2,B2)+_xlfn.CEILING.MATH(C2)",
  ];
  appendFileSync(join(`${file}.ao`, "sheets", "Ferry.md"), `${lines.join("\n")}\n`);
  const r = await runAo(["save", file], { PATH: "" });
  expect(r.exit).toBe(0);
  expect(["E2", "E3", "E4", "E5", "E6", "E7", "E8"].map((at) => held(file, at))).toEqual([
    "NETWORKDAYS.INTL(A2,B2) = 26",
    "WORKDAY.INTL(A2,5)-A2 = 7",
    "ISO.CEILING(C2,2) = 6",
    "ECMA.CEILING(C2,2) = 6",
    "_xlfn.CEILING.PRECISE(C2,2) = 6",
    "_xlfn.CEILING.MATH(C2,2) = 6",
    "NETWORKDAYS.INTL(A2,B2)+_xlfn.CEILING.MATH(C2) = 31",
  ]);
});
